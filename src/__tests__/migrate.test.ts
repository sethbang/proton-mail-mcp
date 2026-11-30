/**
 * `proton-mail-mcp migrate`, against temporary config files only: the real
 * client configs hold Bridge passwords and are never touched by tests.
 */
import { describe, it, expect, beforeEach, afterEach, vi } from "vitest";
import * as fs from "node:fs";
import * as os from "node:os";
import * as path from "node:path";
import { assessEntry, isThisServer, runMigrateCli, writePins } from "../migrate.js";

let dir: string;
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), "pmm-migrate-"));
});
afterEach(() => {
  fs.rmSync(dir, { recursive: true, force: true });
  vi.restoreAllMocks();
});

function writeConfig(name: string, config: unknown, mode = 0o600): string {
  const file = path.join(dir, name);
  fs.writeFileSync(file, JSON.stringify(config, null, 2) + "\n", { mode });
  return file;
}

async function run(args: string[]): Promise<{ code: number; text: string }> {
  const lines: string[] = [];
  vi.spyOn(console, "log").mockImplementation((...a: unknown[]) => void lines.push(a.join(" ")));
  vi.spyOn(console, "error").mockImplementation((...a: unknown[]) => void lines.push(a.join(" ")));
  const code = await runMigrateCli(args, {});
  return { code, text: lines.join("\n") };
}

const npxEntry = {
  command: "npx",
  args: ["-y", "proton-mail-mcp"],
  env: { PROTONMAIL_USERNAME: "me@pm.me", PROTONMAIL_PASSWORD: "s3cret-token" },
};
const bridgeEntry = {
  command: "node",
  args: ["/home/me/proton-mail-mcp/build/index.js"],
  env: {
    PROTONMAIL_USERNAME: "me@pm.me",
    PROTONMAIL_PASSWORD: "bridge-pass",
    PROTONMAIL_HOST: "127.0.0.1",
    PROTONMAIL_PORT: "1029",
    NODE_TLS_REJECT_UNAUTHORIZED: "0",
  },
};
const other = { command: "uvx", args: ["freecad-mcp"], env: { PROTONMAIL_PASSWORD: "unrelated" } };

describe("isThisServer", () => {
  it("recognises npx, pinned npx and checkout paths, and nothing else", () => {
    expect(isThisServer(npxEntry)).toBe(true);
    expect(isThisServer({ command: "npx", args: ["-y", "proton-mail-mcp@1"] })).toBe(true);
    expect(isThisServer(bridgeEntry)).toBe(true);
    expect(isThisServer(other)).toBe(false);
    expect(isThisServer({ command: "node", args: ["/x/proton-mail-mcp-fork/index.js"] })).toBe(false);
  });
});

describe("assessEntry", () => {
  it("pins the 1.x SMTP default only where the host was left unset", () => {
    expect(assessEntry("x", npxEntry).pin).toEqual({ PROTONMAIL_HOST: "smtp.protonmail.ch", PROTONMAIL_PORT: "587" });
    expect(assessEntry("x", bridgeEntry).pin).toEqual({});
  });

  it("doesn't advise removing the TLS workaround when Bridge is on another host", () => {
    const remote = { ...bridgeEntry, env: { ...bridgeEntry.env, IMAP_HOST: "10.0.0.5" } };
    const notes = assessEntry("x", remote).notes.join(" ");
    expect(notes).toMatch(/Keep it, or reach Bridge through a tunnel/);
    expect(notes).not.toContain("10.0.0.5");
  });

  it("advises on the TLS workaround and unpinned npx without changing them", () => {
    expect(assessEntry("x", bridgeEntry).notes.join(" ")).toMatch(/NODE_TLS_REJECT_UNAUTHORIZED=0/);
    expect(assessEntry("x", npxEntry).notes.join(" ")).toMatch(/proton-mail-mcp@1/);
  });
});

describe("runMigrateCli", () => {
  it("reports without writing, and never prints a setting's value", async () => {
    const file = writeConfig("claude_desktop_config.json", {
      mcpServers: { pm: npxEntry, bridge: bridgeEntry, other },
    });
    const before = fs.readFileSync(file, "utf8");
    const { code, text } = await run(["--config", file]);
    expect(code).toBe(0);
    expect(text).toContain('mcpServers."pm"');
    expect(text).toContain('mcpServers."bridge"');
    expect(text).not.toContain('"other"');
    for (const secret of ["s3cret-token", "bridge-pass", "unrelated", "me@pm.me"]) expect(text).not.toContain(secret);
    expect(text).toContain("Run again with --write");
    expect(fs.readFileSync(file, "utf8")).toBe(before);
  });

  it("--write pins only the entries that need it, with a backup that keeps the file's permissions", async () => {
    const file = writeConfig("mcp.json", { mcpServers: { pm: npxEntry, bridge: bridgeEntry, other } });
    const { code, text } = await run(["--write", "--config", file]);
    expect(code).toBe(0);
    expect(text).toMatch(/wrote 1 entry/);
    const after = JSON.parse(fs.readFileSync(file, "utf8"));
    expect(after.mcpServers.pm.env).toEqual({
      ...npxEntry.env,
      PROTONMAIL_HOST: "smtp.protonmail.ch",
      PROTONMAIL_PORT: "587",
    });
    expect(after.mcpServers.bridge).toEqual(bridgeEntry);
    expect(after.mcpServers.other).toEqual(other);
    const backup = `${file}.pre-2.0.0-backup`;
    expect(JSON.parse(fs.readFileSync(backup, "utf8")).mcpServers.pm).toEqual(npxEntry);
    expect(fs.statSync(backup).mode & 0o777).toBe(0o600);
    expect(fs.statSync(file).mode & 0o777).toBe(0o600);
  });

  it("never replaces an earlier backup (release review 2026-11-30)", async () => {
    const file = writeConfig("mcp.json", { mcpServers: { pm: npxEntry } });
    const first = `${file}.pre-2.0.0-backup`;
    fs.writeFileSync(first, "original 1.x config");
    const { code, text } = await run(["--write", "--config", file]);
    expect(code).toBe(0);
    expect(fs.readFileSync(first, "utf8")).toBe("original 1.x config");
    expect(JSON.parse(fs.readFileSync(`${first}.1`, "utf8")).mcpServers.pm).toEqual(npxEntry);
    expect(text).toContain(".pre-2.0.0-backup.1");
  });

  it("finds entries in Claude Code's per-project maps", async () => {
    const file = writeConfig(".claude.json", { projects: { "/home/me/app": { mcpServers: { pm: npxEntry } } } });
    const { text } = await run(["--config", file]);
    expect(text).toContain('projects["/home/me/app"].mcpServers."pm"');
  });

  it("refuses to write a file that changed after it was read", () => {
    const file = writeConfig("mcp.json", { mcpServers: { pm: npxEntry } });
    const stat = fs.statSync(file);
    fs.appendFileSync(file, " ");
    expect(() => writePins(file, stat)).toThrow(/changed while migrate was running/);
    expect(fs.existsSync(`${file}.pre-2.0.0-backup`)).toBe(false);
  });

  it("skips unparseable files and says what to do when nothing is found", async () => {
    const bad = path.join(dir, "bad.json");
    fs.writeFileSync(bad, "{ not json");
    expect((await run(["--config", bad])).text).toMatch(/skipped: not valid JSON/);
    const empty = writeConfig("empty.json", { mcpServers: { other } });
    expect((await run(["--config", empty])).text).toMatch(/No proton-mail-mcp entries found/);
  });

  it("rejects unknown options", async () => {
    expect((await run(["--frobnicate"])).code).toBe(2);
  });
});
