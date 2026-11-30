import { describe, it, expect, beforeAll, afterAll } from "vitest";
import * as fs from "node:fs";
import * as os from "node:os";
import * as path from "node:path";
import {
  resolvePassword,
  loadMailSettings,
  endpointTimeouts,
  ConfigError,
  scrubUnexpandedPlaceholders,
  insecureTlsNotice,
} from "../config.js";

let dir: string;
beforeAll(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), "pmm-config-"));
});
afterAll(() => {
  fs.rmSync(dir, { recursive: true, force: true });
});

describe("resolvePassword", () => {
  it("returns undefined when nothing is set", () => {
    expect(resolvePassword({})).toEqual({ password: undefined, source: undefined });
  });

  it("uses PROTONMAIL_PASSWORD verbatim", () => {
    expect(resolvePassword({ PROTONMAIL_PASSWORD: " p w " })).toEqual({
      password: " p w ",
      source: "PROTONMAIL_PASSWORD",
    });
  });

  it("reads PROTONMAIL_PASSWORD_FILE and strips one trailing newline only", () => {
    const file = path.join(dir, "pw");
    fs.writeFileSync(file, "s3cret \n");
    expect(resolvePassword({ PROTONMAIL_PASSWORD_FILE: file }).password).toBe("s3cret ");
  });

  it("reports an unreadable or empty file without leaking contents", () => {
    expect(() => resolvePassword({ PROTONMAIL_PASSWORD_FILE: path.join(dir, "missing") })).toThrow(/ENOENT/);
    const empty = path.join(dir, "empty");
    fs.writeFileSync(empty, "\n");
    expect(() => resolvePassword({ PROTONMAIL_PASSWORD_FILE: empty })).toThrow(/is empty/);
  });

  it("runs PROTONMAIL_PASSWORD_COMMAND and uses its stdout", () => {
    expect(resolvePassword({ PROTONMAIL_PASSWORD_COMMAND: "printf 'from-cmd\\n'" })).toEqual({
      password: "from-cmd",
      source: "PROTONMAIL_PASSWORD_COMMAND",
    });
  });

  it("reports a failing command by exit status, never by its output", () => {
    let message = "";
    try {
      resolvePassword({ PROTONMAIL_PASSWORD_COMMAND: "echo leaked-secret; exit 3" });
    } catch (e) {
      expect(e).toBeInstanceOf(ConfigError);
      message = (e as Error).message;
    }
    expect(message).toContain("exit status 3");
    expect(message).not.toContain("leaked-secret");
  });

  it("rejects a command that prints nothing", () => {
    expect(() => resolvePassword({ PROTONMAIL_PASSWORD_COMMAND: "true" })).toThrow(/printed nothing/);
  });

  it("refuses more than one source instead of picking silently", () => {
    expect(() => resolvePassword({ PROTONMAIL_PASSWORD: "a", PROTONMAIL_PASSWORD_COMMAND: "printf b" })).toThrow(
      /Set only one of PROTONMAIL_PASSWORD, PROTONMAIL_PASSWORD_COMMAND/,
    );
  });

  it("treats an empty variable as unset", () => {
    expect(resolvePassword({ PROTONMAIL_PASSWORD: "", PROTONMAIL_PASSWORD_COMMAND: "printf b" }).password).toBe("b");
  });
});

describe("endpointTimeouts", () => {
  it("shortens connect and greeting on loopback only", () => {
    expect(endpointTimeouts("127.0.0.1", "IMAP")).toMatchObject({ connectionTimeout: 10_000, greetingTimeout: 10_000 });
    expect(endpointTimeouts("smtp.protonmail.ch", "SMTP")).toMatchObject({
      connectionTimeout: 30_000,
      greetingTimeout: 30_000,
    });
  });

  it("sets an explicit IMAP socket timeout well under imapflow's 300s default", () => {
    expect(endpointTimeouts("127.0.0.1", "IMAP").socketTimeout).toBe(120_000);
    expect(endpointTimeouts("remote.example", "IMAP").socketTimeout).toBe(120_000);
    expect(endpointTimeouts("127.0.0.1", "SMTP").socketTimeout).toBe(60_000);
  });
});

describe("loadMailSettings", () => {
  it("applies the documented defaults", () => {
    const s = loadMailSettings({ PROTONMAIL_USERNAME: "u@example.com", PROTONMAIL_PASSWORD: "p" });
    // Both default to Proton Mail Bridge's out-of-the-box ports (SMTP changed in 2.0.0).
    expect(s.smtp).toMatchObject({ host: "127.0.0.1", port: 1025, secure: false, user: "u@example.com" });
    expect(s.imap).toMatchObject({ host: "127.0.0.1", port: 1143, secure: false, user: "u@example.com", pass: "p" });
    expect(s.passwordSource).toBe("PROTONMAIL_PASSWORD");
    expect(s.smtpHostDefaulted).toBe(true);
  });

  it("keeps an explicit SMTP host, including the pre-2.0.0 default", () => {
    const s = loadMailSettings({ PROTONMAIL_HOST: "smtp.protonmail.ch", PROTONMAIL_PORT: "587" });
    expect(s.smtp).toMatchObject({ host: "smtp.protonmail.ch", port: 587 });
    expect(s.smtpHostDefaulted).toBe(false);
  });

  it("defaults the SMTP port by host: Bridge's 1025 on this machine, 587 elsewhere (release review 2026-11-30)", () => {
    // 1.x defaulted the port to 587 whatever the host, so a 1.x config with
    // only PROTONMAIL_HOST=smtp.protonmail.ch must keep working.
    const port = (env: Record<string, string>) => loadMailSettings(env).smtp.port;
    expect(port({})).toBe(1025);
    expect(port({ PROTONMAIL_HOST: "127.0.0.1" })).toBe(1025);
    expect(port({ PROTONMAIL_HOST: "localhost" })).toBe(1025);
    expect(port({ PROTONMAIL_HOST: "::1" })).toBe(1025);
    expect(port({ PROTONMAIL_HOST: "smtp.protonmail.ch" })).toBe(587);
    expect(port({ PROTONMAIL_HOST: "192.168.1.20" })).toBe(587);
    expect(port({ PROTONMAIL_HOST: "smtp.protonmail.ch", PROTONMAIL_PORT: "465" })).toBe(465);
    expect(port({ PROTONMAIL_HOST: "127.0.0.1", PROTONMAIL_PORT: "1029" })).toBe(1029);
  });

  it("lets IMAP_PASSWORD override the shared password for IMAP only", () => {
    const s = loadMailSettings({ PROTONMAIL_PASSWORD_COMMAND: "printf shared", IMAP_PASSWORD: "imap-only" });
    expect(s.smtp.pass).toBe("shared");
    expect(s.imap.pass).toBe("imap-only");
  });

  it("falls back to defaults for unparseable ports", () => {
    const s = loadMailSettings({ PROTONMAIL_PORT: "abc", IMAP_PORT: "" });
    expect(s.smtp.port).toBe(1025);
    expect(s.imap.port).toBe(1143);
  });
});

describe("scrubUnexpandedPlaceholders", () => {
  it("removes only values that are a whole unexpanded ${user_config.x} reference", () => {
    const env: Record<string, string | undefined> = {
      PROTONMAIL_PASSWORD: "${user_config.password}",
      PROTONMAIL_PASSWORD_COMMAND: "printf ok",
      IMAP_PORT: "${user_config.imap_port}",
      PROTONMAIL_USERNAME: "u@example.com",
      ODD: "prefix ${user_config.x}",
    };
    expect(scrubUnexpandedPlaceholders(env).sort()).toEqual(["IMAP_PORT", "PROTONMAIL_PASSWORD"]);
    expect(env).toEqual({
      PROTONMAIL_PASSWORD_COMMAND: "printf ok",
      PROTONMAIL_USERNAME: "u@example.com",
      ODD: "prefix ${user_config.x}",
    });
    // Without the scrub this would be "Set only one of…" and a NaN-free but wrong port.
    const settings = loadMailSettings(env);
    expect(settings.imap.port).toBe(1143);
    expect(settings.passwordSource).toBe("PROTONMAIL_PASSWORD_COMMAND");
  });
});

describe("insecureTlsNotice", () => {
  it("advises removal only when Bridge is on this machine", () => {
    const local = loadMailSettings({ PROTONMAIL_HOST: "127.0.0.1" });
    expect(insecureTlsNotice(local)).toMatch(/remove it/);
    const remote = loadMailSettings({ IMAP_HOST: "bridge.lan", PROTONMAIL_HOST: "127.0.0.1" });
    const text = insecureTlsNotice(remote);
    expect(text).toMatch(/only valid for 127\.0\.0\.1/);
    expect(text).toContain("bridge.lan");
    expect(text).toMatch(/tunnel/);
  });
});
