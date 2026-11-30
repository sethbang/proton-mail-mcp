import { describe, it, expect, afterEach } from "vitest";
import * as net from "node:net";
import * as path from "node:path";
import {
  probeBanner,
  isGreeting,
  diagnose,
  formatReport,
  renderClientConfig,
  launchCommand,
  PASSWORD_PLACEHOLDER,
} from "../doctor.js";
import { loadMailSettings } from "../config.js";
import { tagMailError } from "../validation.js";

const servers: net.Server[] = [];
const sockets = new Set<net.Socket>();

/** Loopback server that writes `greeting` (if any) on connect, then stays quiet. */
async function listen(greeting?: string): Promise<number> {
  const server = net.createServer((socket) => {
    sockets.add(socket);
    socket.on("error", () => {});
    if (greeting) socket.write(greeting);
  });
  servers.push(server);
  await new Promise<void>((r) => server.listen(0, "127.0.0.1", r));
  return (server.address() as net.AddressInfo).port;
}

async function closedPort(): Promise<number> {
  const port = await listen();
  await new Promise((r) => servers.pop()!.close(r));
  return port;
}

afterEach(async () => {
  for (const s of sockets) s.destroy();
  sockets.clear();
  await Promise.all(servers.splice(0).map((s) => new Promise((r) => s.close(r))));
});

describe("probeBanner", () => {
  it("reads the first line", async () => {
    const port = await listen("* OK [CAPABILITY IMAP4rev1] Proton Mail Bridge 03.27.02\r\n");
    const r = await probeBanner("127.0.0.1", port, false, 1_000);
    expect(r).toEqual({ outcome: "banner", banner: "* OK [CAPABILITY IMAP4rev1] Proton Mail Bridge 03.27.02" });
  });

  it("distinguishes refused from silent", async () => {
    expect((await probeBanner("127.0.0.1", await closedPort(), false, 1_000)).outcome).toBe("refused");
    expect((await probeBanner("127.0.0.1", await listen(), false, 300)).outcome).toBe("silent");
  });

  it("reports a TLS attempt against a plaintext server as tls-error", async () => {
    const port = await listen("* OK plaintext\r\n");
    expect((await probeBanner("127.0.0.1", port, true, 1_000)).outcome).toBe("tls-error");
  });
});

describe("isGreeting", () => {
  it("recognises each protocol's greeting and nothing else", () => {
    expect(isGreeting("IMAP", "* OK ready")).toBe(true);
    expect(isGreeting("IMAP", "* PREAUTH ready")).toBe(true);
    expect(isGreeting("IMAP", "220 smtp ready")).toBe(false);
    expect(isGreeting("SMTP", "220 127.0.0.1 ESMTP Service Ready")).toBe(true);
    expect(isGreeting("SMTP", "220-multi")).toBe(true);
    expect(isGreeting("SMTP", "* OK imap")).toBe(false);
    expect(isGreeting("SMTP", undefined)).toBe(false);
  });
});

describe("diagnose", () => {
  const ok = async () => {};

  it("passes when both endpoints greet and log in", async () => {
    const imap = await listen("* OK Proton Mail Bridge\r\n");
    const smtp = await listen("220 127.0.0.1 ESMTP Service Ready\r\n");
    const settings = loadMailSettings({
      PROTONMAIL_USERNAME: "u@example.com",
      PROTONMAIL_PASSWORD: "p",
      PROTONMAIL_HOST: "127.0.0.1",
      PROTONMAIL_PORT: String(smtp),
      IMAP_PORT: String(imap),
    });
    const report = await diagnose(settings, { verify: { IMAP: ok, SMTP: ok }, scan: false });
    expect(report.ok).toBe(true);
    expect(formatReport(report)).toContain("(Proton Mail Bridge)");
    expect(formatReport(report)).toContain("All checks passed.");
  });

  it("surfaces a rejected login with the Bridge-password explanation", async () => {
    const imap = await listen("* OK Proton Mail Bridge\r\n");
    const smtp = await listen("220 ready\r\n");
    const settings = loadMailSettings({
      PROTONMAIL_USERNAME: "u@example.com",
      PROTONMAIL_PASSWORD: "p",
      PROTONMAIL_HOST: "127.0.0.1",
      PROTONMAIL_PORT: String(smtp),
      IMAP_PORT: String(imap),
    });
    const reject = async () => {
      const err = Object.assign(new Error("Command failed"), { authenticationFailed: true });
      throw tagMailError(err, { service: "IMAP", host: "127.0.0.1", port: imap });
    };
    const report = await diagnose(settings, { verify: { IMAP: reject, SMTP: ok }, scan: false });
    expect(report.ok).toBe(false);
    expect(formatReport(report)).toMatch(/FAIL {2}login: .*Bridge password/);
  });

  it("detects a TLS-mode mismatch and suggests flipping the flag", async () => {
    const imap = await listen("* OK plaintext Bridge\r\n");
    const settings = loadMailSettings({
      PROTONMAIL_USERNAME: "u",
      PROTONMAIL_PASSWORD: "p",
      PROTONMAIL_HOST: "127.0.0.1",
      PROTONMAIL_PORT: String(await closedPort()),
      IMAP_PORT: String(imap),
      IMAP_SECURE: "true",
    });
    const report = await diagnose(settings, { verify: { IMAP: ok, SMTP: ok }, scan: false });
    const ep = report.endpoints.find((e) => e.service === "IMAP")!;
    expect(ep.suggest).toEqual({ IMAP_SECURE: "false" });
    expect(ep.lines.join("\n")).toContain("speaks plain/STARTTLS");
  });

  it("calls out a port held by something that never greets", async () => {
    const squatter = await listen();
    const settings = loadMailSettings({
      PROTONMAIL_USERNAME: "u",
      PROTONMAIL_PASSWORD: "p",
      PROTONMAIL_HOST: "127.0.0.1",
      PROTONMAIL_PORT: String(squatter),
      IMAP_PORT: String(await closedPort()),
    });
    const report = await diagnose(settings, { verify: { IMAP: ok, SMTP: ok }, scan: false });
    const text = formatReport(report);
    expect(text).toContain("another program probably owns this port");
    expect(text).toContain("connection refused - nothing is listening");
  }, 15_000);

  it("flags a remote host paired with one of Bridge's local ports", async () => {
    const settings = loadMailSettings({
      PROTONMAIL_USERNAME: "u",
      PROTONMAIL_PASSWORD: "p",
      // TEST-NET-1 (RFC 5737): never routable, so the probe fails without network access.
      PROTONMAIL_HOST: "192.0.2.1",
      PROTONMAIL_PORT: "1029",
      IMAP_PORT: String(await closedPort()),
    });
    const report = await diagnose(settings, { verify: { IMAP: ok, SMTP: ok }, scan: false });
    expect(formatReport(report)).toContain(
      "1029 is one of Proton Mail Bridge's local ports, but 192.0.2.1 is not this machine - Bridge listens on 127.0.0.1",
    );
  }, 15_000);

  it("labels a false *_SECURE as STARTTLS rather than 'no TLS'", async () => {
    const settings = loadMailSettings({
      PROTONMAIL_USERNAME: "u",
      PROTONMAIL_PASSWORD: "p",
      PROTONMAIL_HOST: "127.0.0.1",
      PROTONMAIL_PORT: String(await closedPort()),
      PROTONMAIL_SECURE: "true",
      IMAP_PORT: String(await closedPort()),
    });
    const text = formatReport(await diagnose(settings, { verify: { IMAP: ok, SMTP: ok }, scan: false }));
    expect(text).toMatch(/IMAP {2}127\.0\.0\.1:\d+ {2}\(IMAP_SECURE=false: STARTTLS if offered\)/);
    expect(text).toMatch(/\(PROTONMAIL_SECURE=true: implicit TLS\)/);
  });

  it("never calls verify (sends credentials) when the port doesn't greet", async () => {
    let verified = false;
    const verify = async () => {
      verified = true;
    };
    const settings = loadMailSettings({
      PROTONMAIL_USERNAME: "u",
      PROTONMAIL_PASSWORD: "p",
      PROTONMAIL_HOST: "127.0.0.1",
      PROTONMAIL_PORT: String(await closedPort()),
      IMAP_PORT: String(await closedPort()),
    });
    await diagnose(settings, { verify: { IMAP: verify, SMTP: verify }, scan: false });
    expect(verified).toBe(false);
  });

  it("explains the changed SMTP default only when PROTONMAIL_HOST is unset", async () => {
    const base = { PROTONMAIL_USERNAME: "u", PROTONMAIL_PASSWORD: "p", PROTONMAIL_PORT: "1", IMAP_PORT: "1" };
    const opts = { verify: { IMAP: ok, SMTP: ok }, scan: false };
    const defaulted = formatReport(await diagnose(loadMailSettings(base), opts));
    expect(defaulted).toContain("PROTONMAIL_HOST is not set, so mail is sent through Proton Mail Bridge");
    expect(defaulted).toContain("PROTONMAIL_HOST=smtp.protonmail.ch and PROTONMAIL_PORT=587");
    const explicit = formatReport(await diagnose(loadMailSettings({ ...base, PROTONMAIL_HOST: "127.0.0.1" }), opts));
    expect(explicit).not.toContain("PROTONMAIL_HOST is not set");
  });

  it("warns that NODE_TLS_REJECT_UNAUTHORIZED=0 is no longer needed, without failing", async () => {
    const base = {
      PROTONMAIL_USERNAME: "u",
      PROTONMAIL_PASSWORD: "p",
      PROTONMAIL_HOST: "127.0.0.1",
      PROTONMAIL_PORT: "1",
      IMAP_PORT: "1",
    };
    const opts = { verify: { IMAP: ok, SMTP: ok }, scan: false };
    const insecure = await diagnose(loadMailSettings({ ...base, NODE_TLS_REJECT_UNAUTHORIZED: "0" }), opts);
    expect(formatReport(insecure)).toMatch(/warn {2}NODE_TLS_REJECT_UNAUTHORIZED=0 is set/);
    expect((await diagnose(loadMailSettings(base), opts)).warnings).toEqual([]);
  });

  it("treats a port that greets but can't do STARTTLS as not Bridge (e.g. Mailpit on 1025)", async () => {
    const catcher = await listen("220 mailpit ESMTP\r\n");
    const imap = await listen("* OK Proton Mail Bridge\r\n");
    const settings = loadMailSettings({
      PROTONMAIL_USERNAME: "u",
      PROTONMAIL_PASSWORD: "p",
      PROTONMAIL_HOST: "127.0.0.1",
      PROTONMAIL_PORT: String(catcher),
      IMAP_PORT: String(imap),
    });
    const noStartTls = async () => {
      const err = Object.assign(new Error("wrong version number"), { startTlsRequired: true });
      throw tagMailError(err, { service: "SMTP", host: "127.0.0.1", port: catcher });
    };
    const report = await diagnose(settings, { verify: { IMAP: ok, SMTP: noStartTls }, scan: false });
    const text = formatReport(report);
    expect(text).toContain("didn't complete STARTTLS, so the login wasn't sent");
    expect(text).toContain("Mailpit");
    expect(text).not.toContain("answered, but not with");
    expect(text).not.toMatch(/flipping/);
  });

  it("lists missing credentials as problems", async () => {
    const settings = loadMailSettings({ PROTONMAIL_HOST: "127.0.0.1", PROTONMAIL_PORT: "1", IMAP_PORT: "1" });
    const report = await diagnose(settings, { verify: { IMAP: ok, SMTP: ok }, scan: false });
    expect(report.problems).toEqual([
      "PROTONMAIL_USERNAME is not set",
      "no password set (PROTONMAIL_PASSWORD, PROTONMAIL_PASSWORD_FILE or PROTONMAIL_PASSWORD_COMMAND)",
    ]);
  });
});

describe("renderClientConfig", () => {
  const entry = "/opt/pmm/build/index.js";

  it("redacts literal passwords, applies suggestions, and keeps quotes ASCII", () => {
    const out = renderClientConfig(
      { PROTONMAIL_USERNAME: "u@example.com", PROTONMAIL_PASSWORD: "hunter2", IMAP_PORT: "1143", UNRELATED: "x" },
      { IMAP_PORT: "1144" },
      entry,
    );
    expect(out).not.toContain("hunter2");
    expect(out).not.toContain("UNRELATED");
    const single = JSON.parse(out.split("\n")[1]);
    expect(single).toEqual({
      command: "node",
      args: [entry],
      env: { PROTONMAIL_USERNAME: "u@example.com", PROTONMAIL_PASSWORD: PASSWORD_PLACEHOLDER, IMAP_PORT: "1144" },
    });
    expect(out).toContain("IMAP_PORT=1144");
    expect(out).not.toMatch(/[“”‘’]/);
  });

  it("keeps a PROTONMAIL_PASSWORD_COMMAND reference and asks for no placeholder", () => {
    const cmd = "security find-generic-password -s proton-bridge -w";
    const out = renderClientConfig({ PROTONMAIL_PASSWORD_COMMAND: cmd }, {}, entry);
    expect(JSON.parse(out.split("\n")[1]).env).toEqual({ PROTONMAIL_PASSWORD_COMMAND: cmd });
    expect(out).not.toContain(PASSWORD_PLACEHOLDER);
  });
});

describe("launchCommand", () => {
  it("uses npx when running from npx's temporary cache", () => {
    const npxPath = path.join("/Users/x/.npm/_npx/abc123/node_modules/proton-mail-mcp/build/index.js");
    expect(launchCommand(npxPath)).toEqual({ command: "npx", args: ["-y", "proton-mail-mcp"] });
  });

  it("uses node + the absolute path for a local checkout", () => {
    expect(launchCommand("/does/not/exist/index.js")).toEqual({
      command: "node",
      args: ["/does/not/exist/index.js"],
    });
  });
});
