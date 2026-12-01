/**
 * Connection settings shared by the MCP server and `proton-mail-mcp doctor`.
 *
 * Both must read the environment identically — a doctor that resolves the
 * password or the timeouts differently from the server would diagnose a
 * configuration the server never actually uses.
 */
import { execSync } from "node:child_process";
import * as fs from "node:fs";
import { isIP } from "node:net";
import * as tls from "node:tls";
import { isLoopbackHost } from "./validation.js";

type Env = Record<string, string | undefined>;

export interface MailEndpoint {
  host: string;
  port: number;
  secure: boolean;
  user: string | undefined;
  pass: string | undefined;
  connectionTimeout: number;
  greetingTimeout: number;
  socketTimeout: number;
  /** Extra TLS options for this endpoint; see tlsOptionsFor. */
  tls: tls.ConnectionOptions | undefined;
}

/**
 * Defaults point both protocols at Proton Mail Bridge with its out-of-the-box
 * ports and STARTTLS, since the read tools need Bridge anyway. Before 2.0.0
 * SMTP defaulted to smtp.protonmail.ch:587 (Proton's SMTP submission service,
 * which needs an SMTP token rather than the Bridge password).
 */
export const DEFAULT_SMTP = { host: "127.0.0.1", port: 1025 } as const;
export const DEFAULT_IMAP = { host: "127.0.0.1", port: 1143 } as const;
/** Proton's SMTP submission port, the 1.x default for every host. */
export const SUBMISSION_PORT = 587;

/**
 * The SMTP port when PROTONMAIL_PORT is unset: Bridge's 1025 for a host on
 * this machine, 587 for any other. 1.x used 587 whatever the host, so a 1.x
 * config naming only PROTONMAIL_HOST=smtp.protonmail.ch keeps working
 * (release review 2026-11-30). Bridge on another machine needs its port set.
 */
export function defaultSmtpPort(host: string): number {
  return isLoopbackHost(host) ? DEFAULT_SMTP.port : SUBMISSION_PORT;
}

/** Shown at startup and by the doctor while PROTONMAIL_HOST is unset. */
export const SMTP_DEFAULT_NOTICE =
  `PROTONMAIL_HOST is not set, so mail is sent through Proton Mail Bridge at ${DEFAULT_SMTP.host}. ` +
  "Before 2.0.0 the default was smtp.protonmail.ch:587; to keep using Proton's SMTP submission service, " +
  "set PROTONMAIL_HOST=smtp.protonmail.ch and PROTONMAIL_PORT=587.";

/**
 * Shown at startup and by the doctor while NODE_TLS_REJECT_UNAUTHORIZED=0 is
 * set. Before 2.0.0 it was the workaround for IMAP over STARTTLS failing on
 * Bridge's certificate; 2.0.0 verifies that certificate properly, but only
 * on 127.0.0.1: the certificate names no other host, so Bridge reached from
 * another machine (or a container) can never pass the check.
 */
export function insecureTlsNotice(settings: Pick<MailSettings, "smtp" | "imap">): string {
  const off = "NODE_TLS_REJECT_UNAUTHORIZED=0 is set, which turns off certificate checks for every connection.";
  const remote = [settings.imap, settings.smtp].filter((e) => !isLoopbackHost(e.host)).map((e) => e.host);
  if (remote.length === 0) {
    return `${off} Since 2.0.0 Bridge's certificate is verified properly, so remove it from the server's environment (if the certificate is then rejected, see the README's Troubleshooting section).`;
  }
  return `${off} Bridge's certificate is only valid for 127.0.0.1, so a connection to ${[...new Set(remote)].join(" / ")} can't pass verification with it removed. If that host is Proton Mail Bridge on another machine, reach it through a tunnel to 127.0.0.1 (e.g. ssh -L 1143:127.0.0.1:1143) and remove the variable; otherwise keep it knowing it disables all certificate checks.`;
}

export interface MailSettings {
  smtp: MailEndpoint;
  imap: MailEndpoint;
  /** PROTONMAIL_HOST was unset, so SMTP uses the Bridge default (changed in 2.0.0). */
  smtpHostDefaulted: boolean;
  /** NODE_TLS_REJECT_UNAUTHORIZED=0 is set, turning off certificate checks process-wide. */
  insecureTls: boolean;
  /** Where the password came from, for diagnostics. Never the password itself. */
  passwordSource: string | undefined;
}

/** A configuration problem whose message is safe to show (it never contains a secret). */
export class ConfigError extends Error {}

const PASSWORD_COMMAND_TIMEOUT_MS = 10_000;

/** A `${user_config.x}` reference a bundle host left unexpanded. */
const UNEXPANDED_PLACEHOLDER = /^\$\{user_config\.[^}]*\}$/;

/**
 * Delete environment variables that still hold an unexpanded
 * `${user_config.x}` placeholder, and return their names.
 *
 * An MCP Bundle maps its settings form onto environment variables through
 * these placeholders. mcpb's reference implementation leaves the placeholder
 * text in place when an optional field has neither a value nor a default.
 * Read as a real value, that text would become a password file path, a
 * password command or a port, and break startup in confusing ways. The
 * bundled manifest gives every optional field a default, so this only guards
 * against hosts and hand-edited manifests that don't.
 */
export function scrubUnexpandedPlaceholders(env: Env): string[] {
  const scrubbed = Object.keys(env).filter((k) => UNEXPANDED_PLACEHOLDER.test(env[k] ?? ""));
  for (const k of scrubbed) delete env[k];
  return scrubbed;
}

function parsePort(raw: string | undefined, fallback: number): number {
  const n = parseInt(raw ?? "", 10);
  return Number.isNaN(n) ? fallback : n;
}

/** Strip one trailing line ending — what `echo`, editors and `security -w` append. */
function chompNewline(value: string): string {
  return value.replace(/\r?\n$/, "");
}

/**
 * Resolve the account password from exactly one of:
 *   PROTONMAIL_PASSWORD          the literal value
 *   PROTONMAIL_PASSWORD_FILE     a file containing it
 *   PROTONMAIL_PASSWORD_COMMAND  a shell command that prints it, e.g. on macOS
 *     /usr/bin/security find-generic-password -s proton-bridge -a you@proton.me -w
 *
 * The indirect forms keep the secret out of every MCP client's config, so a
 * rotated Bridge password is updated in one place instead of in each client.
 * Setting more than one is an error rather than a silent precedence rule.
 *
 * Error messages name the variable but never echo file contents or command
 * output, either of which might be the secret.
 */
export function resolvePassword(env: Env): { password: string | undefined; source: string | undefined } {
  const set = (["PROTONMAIL_PASSWORD", "PROTONMAIL_PASSWORD_FILE", "PROTONMAIL_PASSWORD_COMMAND"] as const).filter(
    (k) => env[k] !== undefined && env[k] !== "",
  );
  if (set.length > 1) {
    throw new ConfigError(`Set only one of ${set.join(", ")} — they are alternative ways to supply the same password.`);
  }
  const [source] = set;
  if (!source) return { password: undefined, source: undefined };

  if (source === "PROTONMAIL_PASSWORD") {
    return { password: env.PROTONMAIL_PASSWORD, source };
  }

  if (source === "PROTONMAIL_PASSWORD_FILE") {
    const file = env.PROTONMAIL_PASSWORD_FILE!;
    let content: string;
    try {
      content = fs.readFileSync(file, "utf8");
    } catch (e) {
      const code = (e as NodeJS.ErrnoException).code ?? "read error";
      throw new ConfigError(`PROTONMAIL_PASSWORD_FILE could not be read (${code}): ${file}`);
    }
    const password = chompNewline(content);
    if (!password) throw new ConfigError(`PROTONMAIL_PASSWORD_FILE is empty: ${file}`);
    return { password, source };
  }

  let output: string;
  try {
    output = execSync(env.PROTONMAIL_PASSWORD_COMMAND!, {
      encoding: "utf8",
      timeout: PASSWORD_COMMAND_TIMEOUT_MS,
      // stdin closed so an interactive prompt fails instead of blocking startup;
      // stderr dropped because it is reported by exit status, not content.
      stdio: ["ignore", "pipe", "ignore"],
    });
  } catch (e) {
    const err = e as { status?: number | null; signal?: string | null };
    const why = err.signal
      ? `killed by ${err.signal} (timeout ${PASSWORD_COMMAND_TIMEOUT_MS / 1000}s?)`
      : `exit status ${err.status ?? "unknown"}`;
    throw new ConfigError(`PROTONMAIL_PASSWORD_COMMAND failed: ${why}. Run it in a terminal to see why.`);
  }
  const password = chompNewline(output);
  if (!password) throw new ConfigError("PROTONMAIL_PASSWORD_COMMAND printed nothing.");
  return { password, source };
}

/**
 * Timeouts for one endpoint.
 *
 * Bridge on loopback answers a TCP connect and its greeting in milliseconds,
 * so 10s is generous there, and much better than 30s of apparent hang when
 * the port is held by something that isn't Bridge. Remote hosts keep 30s.
 *
 * socketTimeout is idle time on an established connection and is deliberately
 * not loopback-dependent: large fetches and searches need it, and a Bridge
 * busy syncing can be slow to answer. IMAP gets 120s, explicitly — the
 * imapflow default is 300s.
 */
export function endpointTimeouts(
  host: string,
  service: "IMAP" | "SMTP",
): Pick<MailEndpoint, "connectionTimeout" | "greetingTimeout" | "socketTimeout"> {
  const local = isLoopbackHost(host);
  return {
    connectionTimeout: local ? 10_000 : 30_000,
    greetingTimeout: local ? 10_000 : 30_000,
    socketTimeout: service === "IMAP" ? 120_000 : 60_000,
  };
}

let loopbackCa: string[] | undefined;

/**
 * TLS options for one endpoint, shared by IMAP and SMTP so they verify alike.
 *
 * Identity: when the host is an IP address, check the certificate against
 * that address. imapflow 1.x's STARTTLS upgrade passed neither a host nor
 * (for an IP) a servername to tls.connect, so Node fell back to checking the
 * certificate against "localhost" — and Bridge's certificate is issued for
 * IP 127.0.0.1 only. imapflow 2 passes the host; this stays as a guard for
 * any client that doesn't. It keeps full verification; it only supplies the
 * name Node should use.
 *
 * Trust: Bridge's certificate is self-signed. Bridge adds it to the macOS
 * keychain on install, and Electron hosts (Claude Desktop's built-in Node)
 * trust the system store, but plain Node only trusts its bundled roots. For
 * loopback hosts, also trust the system store. Elsewhere, set
 * NODE_EXTRA_CA_CERTS to Bridge's exported certificate; it is included in
 * Node's default CAs. Verification is never turned off.
 */
export function tlsOptionsFor(host: string): tls.ConnectionOptions | undefined {
  const options: tls.ConnectionOptions = {};
  if (isIP(host)) {
    options.checkServerIdentity = (_servername, cert) => tls.checkServerIdentity(host, cert);
  }
  if (isLoopbackHost(host)) {
    loopbackCa ??= [...new Set([...tls.getCACertificates("default"), ...tls.getCACertificates("system")])];
    options.ca = loopbackCa;
  }
  return Object.keys(options).length ? options : undefined;
}

/** Read SMTP + IMAP settings from the environment. Throws ConfigError on a bad password source. */
export function loadMailSettings(env: Env): MailSettings {
  const { password, source } = resolvePassword(env);
  const smtpHost = env.PROTONMAIL_HOST || DEFAULT_SMTP.host;
  const imapHost = env.IMAP_HOST || DEFAULT_IMAP.host;
  return {
    smtp: {
      host: smtpHost,
      port: parsePort(env.PROTONMAIL_PORT, defaultSmtpPort(smtpHost)),
      secure: env.PROTONMAIL_SECURE === "true",
      user: env.PROTONMAIL_USERNAME,
      pass: password,
      ...endpointTimeouts(smtpHost, "SMTP"),
      tls: tlsOptionsFor(smtpHost),
    },
    imap: {
      host: imapHost,
      port: parsePort(env.IMAP_PORT, DEFAULT_IMAP.port),
      secure: env.IMAP_SECURE === "true",
      user: env.IMAP_USERNAME || env.PROTONMAIL_USERNAME,
      pass: env.IMAP_PASSWORD || password,
      ...endpointTimeouts(imapHost, "IMAP"),
      tls: tlsOptionsFor(imapHost),
    },
    passwordSource: source,
    smtpHostDefaulted: !env.PROTONMAIL_HOST,
    insecureTls: env.NODE_TLS_REJECT_UNAUTHORIZED === "0",
  };
}
