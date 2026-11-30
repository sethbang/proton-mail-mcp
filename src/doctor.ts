/**
 * `proton-mail-mcp doctor` and the check_connection tool.
 *
 * Automates the diagnosis that otherwise takes lsof, nc and Bridge's logs:
 *   1. Is anything listening on the configured port?
 *   2. Does it greet like the right protocol (IMAP / SMTP), in the configured
 *      TLS mode? If not, does it in the other mode (a SECURE mismatch)?
 *   3. Does the login succeed?
 * When a loopback port fails, it scans Bridge's usual port ranges for a
 * listener that does greet correctly — Bridge moves to the next free port when
 * its default is taken, silently, which strands every client config.
 *
 * Safety: probes only *read the greeting*. Nothing is ever sent to a port the
 * user didn't configure; credentials go only to the configured endpoint, via
 * the same services the server uses. Scan results are suggestions, never
 * applied automatically.
 */
import * as net from "node:net";
import * as tls from "node:tls";
import * as fs from "node:fs";
import * as path from "node:path";
import { loadMailSettings, ConfigError, SMTP_DEFAULT_NOTICE, insecureTlsNotice } from "./config.js";
import type { MailEndpoint, MailSettings } from "./config.js";
import { isLoopbackHost, sanitizeErrorMessage, isStarttlsFailure } from "./validation.js";
import { ImapService } from "./imap-service.js";
import { EmailService } from "./email-service.js";

type Service = "IMAP" | "SMTP";
type Env = Record<string, string | undefined>;

export interface ProbeResult {
  /**
   * banner     — the server sent a first line (see `banner`)
   * refused    — nothing listening
   * silent     — TCP connected but no greeting before the timeout / close
   * tls-error  — TCP connected but the TLS handshake failed
   * unreachable — DNS failure, connect timeout, or another socket error
   */
  outcome: "banner" | "refused" | "silent" | "tls-error" | "unreachable";
  banner?: string;
  detail?: string;
}

/** Connect and read the server's first line. Sends nothing. */
export function probeBanner(host: string, port: number, useTls: boolean, timeoutMs: number): Promise<ProbeResult> {
  return new Promise((resolve) => {
    let settled = false;
    let tcpConnected = false;
    let data = "";
    // rejectUnauthorized: false is safe here because nothing is sent — we only
    // read the greeting. Bridge's certificate is self-signed.
    const socket = useTls
      ? tls.connect({ host, port, rejectUnauthorized: false, servername: net.isIP(host) ? undefined : host })
      : net.connect({ host, port });

    const finish = (result: ProbeResult) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      socket.destroy();
      resolve(result);
    };
    const timer = setTimeout(
      () => finish(tcpConnected ? { outcome: "silent" } : { outcome: "unreachable", detail: "connect timed out" }),
      timeoutMs,
    );

    socket.on("connect", () => {
      tcpConnected = true;
    });
    socket.on("data", (chunk) => {
      data += chunk.toString("latin1");
      const nl = data.indexOf("\n");
      if (nl !== -1) finish({ outcome: "banner", banner: data.slice(0, nl).trim() });
    });
    socket.on("error", (err: NodeJS.ErrnoException) => {
      if (err.code === "ECONNREFUSED") return finish({ outcome: "refused" });
      if (tcpConnected && useTls) return finish({ outcome: "tls-error", detail: err.code ?? err.message });
      finish({ outcome: "unreachable", detail: err.code ?? err.message });
    });
    socket.on("close", () => {
      if (tcpConnected) finish({ outcome: useTls ? "tls-error" : "silent", detail: "closed without a greeting" });
    });
  });
}

/** Does a first line look like this protocol's greeting? */
export function isGreeting(service: Service, banner: string | undefined): boolean {
  if (!banner) return false;
  return service === "IMAP" ? /^\* (OK|PREAUTH)\b/i.test(banner) : /^220[ -]/.test(banner);
}

const isBridgeBanner = (banner: string | undefined) => /proton mail bridge/i.test(banner ?? "");

/**
 * Bridge's defaults are IMAP 1143 / SMTP 1025; when one is taken it walks
 * upward. Ten ports covers every displacement seen in practice.
 */
const SCAN_RANGES: Record<Service, number[]> = {
  IMAP: Array.from({ length: 10 }, (_, i) => 1143 + i),
  SMTP: Array.from({ length: 10 }, (_, i) => 1025 + i),
};

export interface ScanHit {
  port: number;
  secure: boolean;
  bridge: boolean;
}

/** Probe the service's usual Bridge ports in both TLS modes, in parallel. Read-only. */
export async function scanForService(host: string, service: Service, timeoutMs = 1_500): Promise<ScanHit[]> {
  const attempts = SCAN_RANGES[service].flatMap((port) =>
    [false, true].map(async (secure) => {
      const r = await probeBanner(host, port, secure, timeoutMs);
      return r.outcome === "banner" && isGreeting(service, r.banner)
        ? { port, secure, bridge: isBridgeBanner(r.banner) }
        : undefined;
    }),
  );
  const hits = (await Promise.all(attempts)).filter((h): h is ScanHit => h !== undefined);
  // Positively identified Bridge first, then lowest port.
  return hits.sort((a, b) => Number(b.bridge) - Number(a.bridge) || a.port - b.port);
}

export interface EndpointReport {
  service: Service;
  host: string;
  port: number;
  secure: boolean;
  ok: boolean;
  lines: string[];
  /** Env changes that would fix the problem found, e.g. { IMAP_PORT: "1144" }. */
  suggest: Record<string, string>;
}

export interface DoctorReport {
  passwordSource: string | undefined;
  /** Advice that doesn't make a check fail. */
  warnings: string[];
  problems: string[];
  endpoints: EndpointReport[];
  ok: boolean;
}

const VARS: Record<Service, { host: string; port: string; secure: string }> = {
  IMAP: { host: "IMAP_HOST", port: "IMAP_PORT", secure: "IMAP_SECURE" },
  SMTP: { host: "PROTONMAIL_HOST", port: "PROTONMAIL_PORT", secure: "PROTONMAIL_SECURE" },
};

const BRIDGE_HOST = "127.0.0.1";

const modeName = (secure: boolean) => (secure ? "TLS" : "plain/STARTTLS");
/** How a *_SECURE value reads in the report: false still means TLS, via STARTTLS. */
const secureLabel = (secure: boolean) => (secure ? "implicit TLS" : "STARTTLS if offered");

async function diagnoseEndpoint(
  service: Service,
  ep: MailEndpoint,
  verify: () => Promise<void>,
  scan: boolean,
): Promise<EndpointReport> {
  const report: EndpointReport = {
    service,
    host: ep.host,
    port: ep.port,
    secure: ep.secure,
    ok: false,
    lines: [],
    suggest: {},
  };
  const where = `${ep.host}:${ep.port}`;
  const vars = VARS[service];
  const local = isLoopbackHost(ep.host);

  const probe = await probeBanner(ep.host, ep.port, ep.secure, 3_000);
  let startTlsFailed = false;

  if (probe.outcome === "banner" && isGreeting(service, probe.banner)) {
    report.lines.push(
      `ok    ${where} answers as ${service}${isBridgeBanner(probe.banner) ? " (Proton Mail Bridge)" : ""}`,
    );
    if (!ep.user || !ep.pass) {
      report.lines.push("FAIL  no username/password configured, so the login can't be tested");
      return report;
    }
    try {
      await verify();
      report.lines.push("ok    login accepted");
      report.ok = true;
      return report;
    } catch (error) {
      report.lines.push(`FAIL  login: ${sanitizeErrorMessage(error)}`);
      // It greeted, but it isn't Bridge if it can't do STARTTLS: look for
      // where Bridge actually is, as for a port that didn't answer.
      if (!(local && isStarttlsFailure(error))) return report;
      startTlsFailed = true;
    }
  }

  // The configured mode failed. A greeting in the *other* mode means the port
  // is right and only the TLS flag is wrong — a common, cheap fix.
  if (startTlsFailed) {
    // Reported above; go straight to finding Bridge's real port.
  } else if (probe.outcome === "banner") {
    report.lines.push(
      `FAIL  ${where} answered, but not with an ${service} greeting: ${JSON.stringify(probe.banner?.slice(0, 80))}`,
    );
  } else if (probe.outcome === "refused") {
    report.lines.push(`FAIL  connection refused - nothing is listening on ${where}`);
  } else if (probe.outcome === "unreachable") {
    report.lines.push(`FAIL  could not reach ${where} (${probe.detail})`);
  } else {
    const other = await probeBanner(ep.host, ep.port, !ep.secure, 3_000);
    if (other.outcome === "banner" && isGreeting(service, other.banner)) {
      report.lines.push(
        `FAIL  ${where} speaks ${modeName(!ep.secure)}, but ${vars.secure}=${String(ep.secure)} expects ${modeName(ep.secure)}`,
      );
      report.suggest[vars.secure] = String(!ep.secure);
      return report;
    }
    report.lines.push(
      `FAIL  something is listening on ${where} but never sends an ${service} greeting in either TLS mode - ` +
        (local ? "another program probably owns this port, not Proton Mail Bridge" : "check the host and port"),
    );
  }

  // A remote host on one of Bridge's local ports is almost always a Bridge
  // port pasted next to the wrong host (e.g. smtp.protonmail.ch:1029).
  const bridgePortOnRemote = !local && SCAN_RANGES[service].includes(ep.port);
  if (bridgePortOnRemote) {
    report.lines.push(
      `info  ${ep.port} is one of Proton Mail Bridge's local ports, but ${ep.host} is not this machine - Bridge listens on ${BRIDGE_HOST}`,
    );
  }

  if ((local || bridgePortOnRemote) && scan) {
    const scanHost = local ? ep.host : BRIDGE_HOST;
    const [hit] = await scanForService(scanHost, service);
    if (hit) {
      const what = hit.bridge ? `Proton Mail Bridge ${service}` : `an ${service} server`;
      report.lines.push(`info  ${what} answers on ${scanHost}:${hit.port} (${modeName(hit.secure)})`);
      if (!local) report.suggest[vars.host] = scanHost;
      report.suggest[vars.port] = String(hit.port);
      if (hit.secure !== ep.secure) report.suggest[vars.secure] = String(hit.secure);
    } else {
      report.lines.push(
        `info  no ${service} server found on ports ${SCAN_RANGES[service][0]}-${SCAN_RANGES[service].at(-1)} - is Proton Mail Bridge running?`,
      );
    }
  }
  return report;
}

export interface DiagnoseOptions {
  verify: Record<Service, () => Promise<void>>;
  /** Scan nearby loopback ports when a configured one fails. Default true. */
  scan?: boolean;
}

export async function diagnose(settings: MailSettings, opts: DiagnoseOptions): Promise<DoctorReport> {
  const problems: string[] = [];
  if (!settings.smtp.user) problems.push("PROTONMAIL_USERNAME is not set");
  if (!settings.smtp.pass) {
    problems.push("no password set (PROTONMAIL_PASSWORD, PROTONMAIL_PASSWORD_FILE or PROTONMAIL_PASSWORD_COMMAND)");
  }
  const scan = opts.scan ?? true;
  const endpoints = await Promise.all([
    diagnoseEndpoint("IMAP", settings.imap, opts.verify.IMAP, scan),
    diagnoseEndpoint("SMTP", settings.smtp, opts.verify.SMTP, scan),
  ]);
  if (settings.smtpHostDefaulted) endpoints[1].lines.unshift(`info  ${SMTP_DEFAULT_NOTICE}`);
  return {
    passwordSource: settings.passwordSource,
    warnings: settings.insecureTls ? [insecureTlsNotice(settings)] : [],
    problems,
    endpoints,
    ok: problems.length === 0 && endpoints.every((e) => e.ok),
  };
}

export function formatReport(report: DoctorReport): string {
  const out: string[] = [];
  out.push(`Password: ${report.passwordSource ? `from ${report.passwordSource}` : "not set"}`);
  for (const w of report.warnings) out.push(`warn  ${w}`);
  for (const p of report.problems) out.push(`FAIL  ${p}`);
  for (const ep of report.endpoints) {
    const secureVar = VARS[ep.service].secure;
    out.push(
      "",
      `${ep.service}  ${ep.host}:${ep.port}  (${secureVar}=${String(ep.secure)}: ${secureLabel(ep.secure)})`,
    );
    for (const line of ep.lines) out.push(`  ${line}`);
    for (const [k, v] of Object.entries(ep.suggest)) out.push(`  fix   ${k}=${v}`);
  }
  out.push("");
  if (report.ok) {
    out.push("All checks passed.");
  } else {
    const fixes = report.endpoints.some((e) => Object.keys(e.suggest).length > 0);
    out.push(
      fixes
        ? "Problems found. Apply the fixes above, or run `proton-mail-mcp doctor --print-config` for a ready-to-paste config with them applied."
        : "Problems found - see the FAIL lines above.",
    );
  }
  return out.join("\n");
}

/** Env vars carried into a printed config, in display order. */
const CONFIG_KEYS = [
  "PROTONMAIL_USERNAME",
  "PROTONMAIL_PASSWORD",
  "PROTONMAIL_PASSWORD_FILE",
  "PROTONMAIL_PASSWORD_COMMAND",
  "PROTONMAIL_HOST",
  "PROTONMAIL_PORT",
  "PROTONMAIL_SECURE",
  "IMAP_HOST",
  "IMAP_PORT",
  "IMAP_SECURE",
  "IMAP_USERNAME",
  "IMAP_PASSWORD",
  "NODE_TLS_REJECT_UNAUTHORIZED",
  "DEBUG",
  "READONLY",
  "RESTRICT_OUTBOUND_TO_SELF",
  "ALLOW_FILE_DOWNLOAD_DIR",
  "ALLOW_FILE_ATTACH_DIR",
  "ALLOW_EMPTY_FOLDER",
] as const;

/** Literal secrets are replaced with this; _FILE / _COMMAND references are kept as-is. */
export const PASSWORD_PLACEHOLDER = "REPLACE_WITH_BRIDGE_PASSWORD";

/**
 * How a client should launch this server. A run from npx's cache gets the npx
 * form — that directory is temporary, so an absolute path into it would break.
 */
export function launchCommand(entry: string | undefined): { command: string; args: string[] } {
  if (!entry || entry.split(path.sep).includes("_npx")) {
    return { command: "npx", args: ["-y", "proton-mail-mcp"] };
  }
  let resolved = entry;
  try {
    resolved = fs.realpathSync(entry);
  } catch {
    // keep as given
  }
  return { command: "node", args: [resolved] };
}

/**
 * Ready-to-paste client config in the three shapes clients ask for. Built with
 * JSON.stringify so the quotes are always plain ASCII — copying from rendered
 * markdown is how curly quotes get into a config.
 */
export function renderClientConfig(env: Env, suggestions: Record<string, string>, entry: string | undefined): string {
  const vars: Record<string, string> = {};
  for (const key of CONFIG_KEYS) {
    const value = suggestions[key] ?? env[key];
    if (value === undefined || value === "") continue;
    vars[key] = key === "PROTONMAIL_PASSWORD" || key === "IMAP_PASSWORD" ? PASSWORD_PLACEHOLDER : value;
  }
  if (!vars.PROTONMAIL_PASSWORD && !vars.PROTONMAIL_PASSWORD_FILE && !vars.PROTONMAIL_PASSWORD_COMMAND) {
    vars.PROTONMAIL_PASSWORD = PASSWORD_PLACEHOLDER;
  }
  const server = { ...launchCommand(entry), env: vars };
  const needsPassword = Object.values(vars).includes(PASSWORD_PLACEHOLDER);

  return [
    "Single server (forms with a 'paste config' box):",
    JSON.stringify(server),
    "",
    "Full file (claude_desktop_config.json, Cursor, and most JSON configs):",
    JSON.stringify({ mcpServers: { "proton-mail": server } }, null, 2),
    "",
    "Env lines (forms with a KEY=VALUE box):",
    ...Object.entries(vars).map(([k, v]) => `${k}=${v}`),
    ...(needsPassword
      ? [
          "",
          `Replace ${PASSWORD_PLACEHOLDER} with the Bridge password (Bridge -> your account -> mailbox details),`,
          "or set PROTONMAIL_PASSWORD_COMMAND instead to keep it out of the config (see README).",
        ]
      : []),
  ].join("\n");
}

const HELP = `Usage: proton-mail-mcp doctor [--print-config] [--no-scan]

Checks the IMAP (Proton Mail Bridge) and SMTP connections configured by the
environment: that each port is open, speaks the right protocol in the right
TLS mode, and accepts the login. If a loopback port fails, scans Bridge's usual
port ranges and suggests the ports it finds.

  --print-config  also print a ready-to-paste client config, fixes applied
  --no-scan       don't scan for Bridge on other ports

Exits 0 when every check passes, 1 otherwise.`;

export async function runDoctorCli(args: string[], env: Env): Promise<number> {
  if (args.includes("--help") || args.includes("-h")) {
    console.log(HELP);
    return 0;
  }
  const unknown = args.filter((a) => !["--print-config", "--no-scan"].includes(a));
  if (unknown.length > 0) {
    console.error(`Unknown option: ${unknown.join(" ")}\n\n${HELP}`);
    return 2;
  }

  let settings: MailSettings;
  try {
    settings = loadMailSettings(env);
  } catch (error) {
    if (!(error instanceof ConfigError)) throw error;
    console.log(`FAIL  ${error.message}`);
    return 1;
  }

  const imap = new ImapService({
    ...settings.imap,
    auth: { user: settings.imap.user ?? "", pass: settings.imap.pass ?? "" },
  });
  const smtp = new EmailService({
    ...settings.smtp,
    auth: { user: settings.smtp.user ?? "", pass: settings.smtp.pass ?? "" },
  });
  // EmailService logs failures to stderr itself; the report already says it.
  const quiet =
    <T>(fn: () => Promise<T>) =>
    async () => {
      const original = console.error;
      console.error = () => {};
      try {
        await fn();
      } finally {
        console.error = original;
      }
    };

  console.log("proton-mail-mcp doctor\n");
  const report = await diagnose(settings, {
    verify: { IMAP: () => imap.verifyConnection(), SMTP: quiet(() => smtp.verifyConnection()) },
    scan: !args.includes("--no-scan"),
  });
  console.log(formatReport(report));

  if (args.includes("--print-config")) {
    const suggestions = Object.assign({}, ...report.endpoints.map((e) => e.suggest));
    console.log(`\n${renderClientConfig(env, suggestions, process.argv[1])}`);
  }
  return report.ok ? 0 : 1;
}
