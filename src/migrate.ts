/**
 * `proton-mail-mcp migrate`: find this server's entries in MCP client
 * configs and say what 2.0.0 changes for each.
 *
 * Reports by default. `--write` makes exactly one kind of edit: an entry
 * that left PROTONMAIL_HOST unset relied on the 1.x SMTP default
 * (smtp.protonmail.ch:587), so it gets that pinned and keeps working as it
 * did. Everything else is advice, because it needs a person to decide:
 * whether NODE_TLS_REJECT_UNAUTHORIZED can go depends on whether this
 * machine trusts Bridge's certificate, which only check_connection can show.
 *
 * Client configs hold Bridge passwords, so this prints env keys, never
 * values. Writes go through a backup (same permissions as the original) and
 * an atomic rename, and are abandoned if the file changed after it was read;
 * Claude Code rewrites ~/.claude.json while it runs.
 */
import * as fs from "node:fs";
import * as os from "node:os";
import * as path from "node:path";
import { isLoopbackHost } from "./validation.js";

type Env = Record<string, string | undefined>;

interface ServerEntry {
  command?: unknown;
  args?: unknown;
  env?: Record<string, unknown>;
}

export interface Finding {
  /** Where the entry lives, e.g. "mcpServers.protonmail". */
  location: string;
  /** What changes, in the order shown. */
  notes: string[];
  /** Env keys --write would add, with their values (not secrets). */
  pin: Record<string, string>;
}

export interface FileReport {
  file: string;
  client: string;
  findings: Finding[];
  /** Set when the file exists but couldn't be read as JSON. */
  error?: string;
}

/** Known client config files, for this platform. */
export function knownConfigFiles(env: Env = process.env, cwd = process.cwd()): Array<{ file: string; client: string }> {
  const home = os.homedir();
  const appData = env.APPDATA ?? path.join(home, "AppData", "Roaming");
  const desktop =
    process.platform === "darwin"
      ? path.join(home, "Library", "Application Support", "Claude", "claude_desktop_config.json")
      : process.platform === "win32"
        ? path.join(appData, "Claude", "claude_desktop_config.json")
        : path.join(env.XDG_CONFIG_HOME ?? path.join(home, ".config"), "Claude", "claude_desktop_config.json");
  return [
    { file: desktop, client: "Claude Desktop" },
    { file: path.join(home, ".claude.json"), client: "Claude Code (user and per-project)" },
    { file: path.join(cwd, ".mcp.json"), client: "Claude Code (this project)" },
    { file: path.join(home, ".cursor", "mcp.json"), client: "Cursor" },
    { file: path.join(home, ".codeium", "windsurf", "mcp_config.json"), client: "Windsurf" },
    { file: path.join(cwd, ".vscode", "mcp.json"), client: "VS Code (this project)" },
  ];
}

/** Whether an entry launches this server (npx form or a path to a checkout/install). */
export function isThisServer(entry: ServerEntry): boolean {
  const parts = [entry.command, ...(Array.isArray(entry.args) ? entry.args : [])].filter(
    (p): p is string => typeof p === "string",
  );
  return parts.some((p) => /(^|[/\\@])proton-mail-mcp(@[^/\\\s]*)?($|[/\\])/.test(p) || p === "proton-mail-mcp");
}

/** Every server map in a parsed config: top level, Claude Code projects, VS Code's "servers". */
function serverMaps(config: Record<string, unknown>): Array<{ prefix: string; servers: Record<string, ServerEntry> }> {
  const maps: Array<{ prefix: string; servers: Record<string, ServerEntry> }> = [];
  const add = (prefix: string, value: unknown) => {
    if (value && typeof value === "object" && !Array.isArray(value)) {
      maps.push({ prefix, servers: value as Record<string, ServerEntry> });
    }
  };
  add("mcpServers", config.mcpServers);
  add("servers", config.servers);
  const projects = config.projects;
  if (projects && typeof projects === "object") {
    for (const [dir, project] of Object.entries(projects as Record<string, Record<string, unknown>>)) {
      add(`projects[${JSON.stringify(dir)}].mcpServers`, project?.mcpServers);
    }
  }
  return maps;
}

/** What 2.0.0 changes for one entry. */
export function assessEntry(location: string, entry: ServerEntry): Finding {
  const env = (entry.env ?? {}) as Record<string, unknown>;
  const has = (k: string) => typeof env[k] === "string" && env[k] !== "";
  const notes: string[] = [];
  const pin: Record<string, string> = {};

  if (!has("PROTONMAIL_HOST")) {
    pin.PROTONMAIL_HOST = "smtp.protonmail.ch";
    if (!has("PROTONMAIL_PORT")) pin.PROTONMAIL_PORT = "587";
    notes.push(
      "PROTONMAIL_HOST isn't set, so 1.x sent mail via smtp.protonmail.ch:587 and 2.0 sends via Bridge at 127.0.0.1:1025. " +
        `--write pins ${Object.keys(pin).join(" and ")} to keep the 1.x behaviour. ` +
        "If you meant to send through Bridge, set PROTONMAIL_HOST=127.0.0.1 and Bridge's SMTP port yourself instead (and don't use --write for this entry).",
    );
  }
  if (env.NODE_TLS_REJECT_UNAUTHORIZED === "0") {
    // Host values are compared, never printed.
    const hosts = [env.IMAP_HOST, env.PROTONMAIL_HOST].map((h) => (typeof h === "string" && h ? h : "127.0.0.1"));
    notes.push(
      hosts.every((h) => isLoopbackHost(h))
        ? "NODE_TLS_REJECT_UNAUTHORIZED=0 turns off certificate checks for the whole server. 2.0 verifies Bridge's certificate itself: remove it, restart the client, and run check_connection. Not changed by --write."
        : "NODE_TLS_REJECT_UNAUTHORIZED=0 turns off certificate checks for the whole server, but this entry reaches a mail host other than this machine, and Bridge's certificate is only valid for 127.0.0.1. Keep it, or reach Bridge through a tunnel to 127.0.0.1 and then remove it. Not changed by --write.",
    );
  }
  const args = Array.isArray(entry.args) ? entry.args.filter((a): a is string => typeof a === "string") : [];
  if (entry.command === "npx" && args.includes("proton-mail-mcp")) {
    notes.push(
      'Runs the latest release through npx, so it moves to 2.0 on its own. To stay on 1.x for now, use "proton-mail-mcp@1" in args.',
    );
  }
  return { location, notes, pin };
}

/** Assess every entry of this server in one config file. */
export function assessFile(file: string, client: string): FileReport | undefined {
  let text: string;
  try {
    text = fs.readFileSync(file, "utf8");
  } catch {
    return undefined; // Not installed / no such file.
  }
  let config: Record<string, unknown>;
  try {
    config = JSON.parse(text);
  } catch (e) {
    return { file, client, findings: [], error: `not valid JSON (${(e as Error).message})` };
  }
  const findings: Finding[] = [];
  for (const { prefix, servers } of serverMaps(config)) {
    for (const [name, entry] of Object.entries(servers)) {
      if (entry && typeof entry === "object" && isThisServer(entry)) {
        findings.push(assessEntry(`${prefix}.${JSON.stringify(name)}`, entry));
      }
    }
  }
  return { file, client, findings };
}

/**
 * Apply the pins to one file: backup, then write a temp file and rename it
 * over the original, unless the file changed since `readAt`.
 */
export function writePins(
  file: string,
  readAt: { mtimeMs: number; size: number },
): { backup: string; changed: number } {
  const before = fs.statSync(file);
  if (before.mtimeMs !== readAt.mtimeMs || before.size !== readAt.size) {
    throw new Error(
      `${file} changed while migrate was running (another program saved it). Nothing was written; run migrate again.`,
    );
  }
  const text = fs.readFileSync(file, "utf8");
  const config = JSON.parse(text) as Record<string, unknown>;
  let changed = 0;
  for (const { servers } of serverMaps(config)) {
    for (const entry of Object.values(servers)) {
      if (!entry || typeof entry !== "object" || !isThisServer(entry)) continue;
      const { pin } = assessEntry("", entry);
      if (Object.keys(pin).length === 0) continue;
      entry.env = { ...(entry.env ?? {}), ...pin };
      changed++;
    }
  }
  const base = `${file}.pre-2.0.0-backup`;
  if (changed === 0) return { backup: base, changed };

  const mode = before.mode & 0o777;
  // Never replace an earlier backup: a second --write (say, after adding an
  // entry) would otherwise overwrite the original 1.x config with an already
  // migrated one (release review 2026-11-30). COPYFILE_EXCL makes it atomic.
  let backup = base;
  for (let n = 1; ; n++) {
    try {
      fs.copyFileSync(file, backup, fs.constants.COPYFILE_EXCL);
      break;
    } catch (e) {
      if ((e as NodeJS.ErrnoException).code !== "EEXIST") throw e;
      backup = `${base}.${n}`;
    }
  }
  fs.chmodSync(backup, mode);
  const tmp = `${file}.migrate-${process.pid}.tmp`;
  const indent = /^\{\n(\t| +)/.exec(text)?.[1] ?? "  ";
  fs.writeFileSync(tmp, JSON.stringify(config, null, indent) + (text.endsWith("\n") ? "\n" : ""), { mode });
  const again = fs.statSync(file);
  if (again.mtimeMs !== before.mtimeMs || again.size !== before.size) {
    fs.rmSync(tmp, { force: true });
    throw new Error(`${file} changed while migrate was writing it. Nothing was written; run migrate again.`);
  }
  fs.renameSync(tmp, file);
  return { backup, changed };
}

const HELP = `Usage: proton-mail-mcp migrate [--write] [--config <file>]...

Finds this server in MCP client configs (Claude Desktop, Claude Code, Cursor,
Windsurf, VS Code project files) and reports what 2.0.0 changes for each entry.
Prints setting names only, never their values.

  --write          Pin PROTONMAIL_HOST=smtp.protonmail.ch (and PROTONMAIL_PORT=587)
                   on entries that relied on the 1.x default, keeping their behaviour.
                   Backs each file up first. Close the client before writing.
  --config <file>  Check this file instead of the known locations (repeatable).
  --help           Show this help.`;

export async function runMigrateCli(args: string[], env: Env = process.env): Promise<number> {
  let write = false;
  const configs: string[] = [];
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === "--write") write = true;
    else if (a === "--config" && args[i + 1]) configs.push(path.resolve(args[++i]));
    else if (a === "--help" || a === "-h") {
      console.log(HELP);
      return 0;
    } else {
      console.error(`Unknown option: ${a}\n\n${HELP}`);
      return 2;
    }
  }

  const targets = configs.length
    ? configs.map((file) => ({ file, client: "given with --config" }))
    : knownConfigFiles(env);
  const out: string[] = ["proton-mail-mcp migrate (to 2.0.0)", ""];
  let entries = 0;
  let pending = 0;
  let failed = false;

  for (const { file, client } of targets) {
    const stat = fs.existsSync(file) ? fs.statSync(file) : undefined;
    const report = assessFile(file, client);
    if (!report) {
      if (configs.length) out.push(`${file}: not found`, "");
      continue;
    }
    if (report.error) {
      out.push(`${client}: ${file}`, `  skipped: ${report.error}`, "");
      continue;
    }
    if (report.findings.length === 0) continue;
    out.push(`${client}: ${file}`);
    for (const f of report.findings) {
      entries++;
      out.push(`  ${f.location}`);
      if (f.notes.length === 0) out.push("    ok    nothing to change");
      for (const n of f.notes) out.push(`    note  ${n}`);
      if (Object.keys(f.pin).length) pending++;
    }
    if (write && stat && report.findings.some((f) => Object.keys(f.pin).length)) {
      try {
        const { backup, changed } = writePins(file, stat);
        out.push(`  wrote ${changed} entr${changed === 1 ? "y" : "ies"} (backup: ${backup})`);
      } catch (e) {
        failed = true;
        out.push(`  NOT WRITTEN: ${(e as Error).message}`);
      }
    }
    out.push("");
  }

  if (entries === 0) {
    out.push(
      "No proton-mail-mcp entries found. If your client keeps its config elsewhere, pass it with --config <file>.",
      "Installed as a Claude Desktop extension (.mcpb)? Nothing to migrate: update the extension and check its settings.",
    );
  } else if (pending && !write) {
    out.push("Run again with --write to pin the 1.x SMTP settings shown above, then restart the clients.");
  } else if (write) {
    out.push("Restart the affected clients, then run check_connection in each.");
  }
  out.push("Full guide: MIGRATION.md (https://github.com/sethbang/proton-mail-mcp/blob/main/MIGRATION.md)");
  console.log(out.join("\n"));
  return failed ? 1 : 0;
}
