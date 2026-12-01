/**
 * TLS certificate verification against Proton Mail Bridge-shaped servers.
 *
 * Bridge's certificate is self-signed with a single subjectAltName,
 * IP:127.0.0.1. imapflow's STARTTLS upgrade calls tls.connect without a host,
 * so Node checks the certificate against "localhost" and rejects it. These
 * tests use certificates of exactly that shape, over real sockets, and show
 * that verification passes for the configured IP and still fails for any
 * other. The fixture CA is passed explicitly, standing in for the system
 * keychain that holds Bridge's certificate on a real machine.
 */
import { describe, it, expect, beforeAll, afterAll, afterEach } from "vitest";
import { execFileSync } from "node:child_process";
import * as fs from "node:fs";
import * as net from "node:net";
import * as os from "node:os";
import * as path from "node:path";
import * as tls from "node:tls";
import { ImapService } from "../imap-service.js";
import { EmailService } from "../email-service.js";
import { tlsOptionsFor } from "../config.js";
import { sanitizeErrorMessage } from "../validation.js";

let dir: string;
const certs: Record<string, { key: string; cert: string }> = {};

/** Self-signed certificate whose only subjectAltName is the given IP, like Bridge's. */
function makeCert(ip: string): { key: string; cert: string } {
  const key = path.join(dir, `${ip}.key`);
  const cert = path.join(dir, `${ip}.crt`);
  execFileSync(
    "openssl",
    [
      "req",
      "-x509",
      "-newkey",
      "rsa:2048",
      "-nodes",
      "-days",
      "1",
      "-keyout",
      key,
      "-out",
      cert,
      "-subj",
      `/O=Test Bridge/CN=${ip}`,
      "-addext",
      `subjectAltName=IP:${ip}`,
    ],
    { stdio: "ignore" },
  );
  return { key: fs.readFileSync(key, "utf8"), cert: fs.readFileSync(cert, "utf8") };
}

beforeAll(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), "pmm-tls-"));
  certs.good = makeCert("127.0.0.1");
  certs.wrongIp = makeCert("127.0.0.2");
});

afterAll(() => {
  fs.rmSync(dir, { recursive: true, force: true });
});

const servers: net.Server[] = [];
afterEach(async () => {
  await Promise.all(servers.splice(0).map((s) => new Promise((r) => s.close(r))));
});

/**
 * Minimal IMAP server: greets, upgrades on STARTTLS (or starts in TLS), and
 * refuses every login. Reaching the refusal proves the TLS handshake passed.
 */
async function imapServer(mode: "starttls" | "implicit", pair: { key: string; cert: string }): Promise<number> {
  const speak = (socket: net.Socket, capabilities: string, onStartTls?: () => void) => {
    let buffer = "";
    const onData = (chunk: Buffer) => {
      buffer += chunk.toString("utf8");
      let nl: number;
      while ((nl = buffer.indexOf("\r\n")) >= 0) {
        const line = buffer.slice(0, nl);
        buffer = buffer.slice(nl + 2);
        const [tag, command = ""] = line.split(" ");
        const cmd = command.toUpperCase();
        if (cmd === "STARTTLS" && onStartTls) {
          socket.off("data", onData);
          socket.write(`${tag} OK Begin TLS negotiation now\r\n`, onStartTls);
          return;
        } else if (cmd === "CAPABILITY") {
          socket.write(`* CAPABILITY ${capabilities}\r\n${tag} OK done\r\n`);
        } else if (cmd === "LOGIN" || cmd === "AUTHENTICATE") {
          socket.write(`${tag} NO [AUTHENTICATIONFAILED] Invalid credentials\r\n`);
        } else if (cmd === "LOGOUT") {
          socket.end(`* BYE\r\n${tag} OK bye\r\n`);
        } else {
          socket.write(`${tag} OK done\r\n`);
        }
      }
    };
    socket.on("data", onData);
    socket.on("error", () => {});
  };

  const afterTls = (secure: tls.TLSSocket) => {
    secure.on("error", () => {});
    speak(secure, "IMAP4rev1 AUTH=PLAIN");
  };

  const server =
    mode === "implicit"
      ? tls.createServer({ key: pair.key, cert: pair.cert }, (s) => {
          afterTls(s);
          s.write("* OK [CAPABILITY IMAP4rev1 AUTH=PLAIN] Test Bridge ready\r\n");
        })
      : net.createServer((socket) => {
          socket.write("* OK [CAPABILITY IMAP4rev1 STARTTLS LOGINDISABLED] Test Bridge ready\r\n");
          speak(socket, "IMAP4rev1 STARTTLS LOGINDISABLED", () => {
            afterTls(new tls.TLSSocket(socket, { isServer: true, key: pair.key, cert: pair.cert }));
          });
        });
  server.on("tlsClientError", () => {});
  servers.push(server);
  await new Promise<void>((r) => server.listen(0, "127.0.0.1", r));
  return (server.address() as net.AddressInfo).port;
}

/** Minimal implicit-TLS SMTP server that refuses every login. */
async function smtpServer(pair: { key: string; cert: string }): Promise<number> {
  const server = tls.createServer({ key: pair.key, cert: pair.cert }, (socket) => {
    socket.on("error", () => {});
    socket.write("220 127.0.0.1 ESMTP Test Bridge\r\n");
    socket.on("data", (chunk) => {
      for (const line of chunk.toString("utf8").split("\r\n").filter(Boolean)) {
        if (/^EHLO/i.test(line)) socket.write("250-127.0.0.1\r\n250 AUTH PLAIN LOGIN\r\n");
        else if (/^AUTH/i.test(line)) socket.write("535 5.7.8 Authentication failed\r\n");
        else if (/^QUIT/i.test(line)) socket.end("221 bye\r\n");
        else socket.write("250 ok\r\n");
      }
    });
  });
  server.on("tlsClientError", () => {});
  servers.push(server);
  await new Promise<void>((r) => server.listen(0, "127.0.0.1", r));
  return (server.address() as net.AddressInfo).port;
}

/** The production TLS options for 127.0.0.1, trusting the fixture CA in place of the keychain. */
function tlsFor(trusted: { cert: string }): tls.ConnectionOptions {
  return { ...tlsOptionsFor("127.0.0.1"), ca: [trusted.cert] };
}

function imapService(port: number, secure: boolean, tlsOptions: tls.ConnectionOptions | undefined): ImapService {
  return new ImapService({
    host: "127.0.0.1",
    port,
    secure,
    auth: { user: "u@example.com", pass: "wrong" },
    connectionTimeout: 3_000,
    greetingTimeout: 3_000,
    socketTimeout: 3_000,
    tls: tlsOptions,
  });
}

async function failure(fn: () => Promise<unknown>): Promise<Error & { code?: string; authenticationFailed?: boolean }> {
  try {
    await fn();
  } catch (e) {
    return e as Error & { code?: string; authenticationFailed?: boolean };
  }
  throw new Error("expected a failure");
}

describe("tlsOptionsFor", () => {
  it("pins identity to the configured IP and trusts the system store on loopback", () => {
    const opts = tlsOptionsFor("127.0.0.1")!;
    expect(typeof opts.checkServerIdentity).toBe("function");
    expect(Array.isArray(opts.ca) && opts.ca.length).toBeTruthy();
  });

  it("leaves hostnames to Node's own SNI and identity check", () => {
    expect(tlsOptionsFor("smtp.protonmail.ch")).toBeUndefined();
    expect(tlsOptionsFor("localhost")?.checkServerIdentity).toBeUndefined();
  });
});

describe("IMAP against a Bridge-shaped certificate", () => {
  it("passes TLS over STARTTLS and reaches the login", async () => {
    const port = await imapServer("starttls", certs.good);
    const err = await failure(() => imapService(port, false, tlsFor(certs.good)).verifyConnection());
    expect(err.authenticationFailed, err.message).toBe(true);
  });

  it("passes TLS over implicit TLS and reaches the login", async () => {
    const port = await imapServer("implicit", certs.good);
    const err = await failure(() => imapService(port, true, tlsFor(certs.good)).verifyConnection());
    expect(err.authenticationFailed, err.message).toBe(true);
  });

  it("imapflow 2 checks the STARTTLS certificate against the configured IP even without our identity fix", async () => {
    // imapflow 1.x checked it against "localhost", which tlsOptionsFor's
    // checkServerIdentity works around; 2.x passes the host itself. The
    // workaround stays for older imapflow and costs nothing here.
    const port = await imapServer("starttls", certs.good);
    const err = await failure(() => imapService(port, false, { ca: [certs.good.cert] }).verifyConnection());
    expect(err.code).toBeUndefined();
    expect(err.authenticationFailed, err.message).toBe(true);
  });

  it("still rejects a certificate issued for a different IP", async () => {
    const port = await imapServer("starttls", certs.wrongIp);
    const err = await failure(() => imapService(port, false, tlsFor(certs.wrongIp)).verifyConnection());
    expect(err.code).toBe("ERR_TLS_CERT_ALTNAME_INVALID");
    expect(err.authenticationFailed).toBeFalsy();
  });

  it("still rejects an untrusted certificate, and says how to trust Bridge's", async () => {
    const port = await imapServer("starttls", certs.good);
    const err = await failure(() => imapService(port, false, tlsOptionsFor("127.0.0.1")).verifyConnection());
    expect(err.code).toBe("DEPTH_ZERO_SELF_SIGNED_CERT");
    const message = sanitizeErrorMessage(err);
    expect(message).toContain("TLS certificate was rejected");
    expect(message).toContain("NODE_EXTRA_CA_CERTS");
    expect(message).not.toMatch(/flipping/);
  });
});

describe("SMTP against a Bridge-shaped certificate", () => {
  function smtp(port: number, tlsOptions: tls.ConnectionOptions | undefined): EmailService {
    return new EmailService({
      host: "127.0.0.1",
      port,
      secure: true,
      auth: { user: "u@example.com", pass: "wrong" },
      connectionTimeout: 3_000,
      greetingTimeout: 3_000,
      socketTimeout: 3_000,
      tls: tlsOptions,
    });
  }

  it("passes TLS and reaches the login", async () => {
    const port = await smtpServer(certs.good);
    const err = await failure(() => smtp(port, tlsFor(certs.good)).verifyConnection());
    expect((err as { code?: string }).code).toBe("EAUTH");
  });

  it("still rejects a certificate issued for a different IP", async () => {
    const port = await smtpServer(certs.wrongIp);
    const err = await failure(() => smtp(port, tlsFor(certs.wrongIp)).verifyConnection());
    expect(err.message).toMatch(/altnames/);
  });
});

/**
 * A local mail catcher (Mailpit, MailHog) defaults to port 1025, Bridge's
 * SMTP port, and offers no STARTTLS. Without SSL the client must refuse to
 * authenticate rather than hand it the Bridge password in the clear.
 */
describe("SMTP without STARTTLS", () => {
  it("never sends AUTH to a plaintext server that doesn't offer STARTTLS", async () => {
    const seen: string[] = [];
    const server = net.createServer((socket) => {
      socket.on("error", () => {});
      socket.write("220 mailpit ESMTP\r\n");
      socket.on("data", (chunk) => {
        for (const line of chunk.toString("utf8").split("\r\n").filter(Boolean)) {
          seen.push(line);
          if (/^EHLO/i.test(line)) socket.write("250-mailpit\r\n250 AUTH PLAIN LOGIN\r\n");
          else if (/^QUIT/i.test(line)) socket.end("221 bye\r\n");
          else socket.write("250 ok\r\n");
        }
      });
    });
    servers.push(server);
    await new Promise<void>((r) => server.listen(0, "127.0.0.1", r));
    const port = (server.address() as net.AddressInfo).port;

    const smtp = new EmailService({
      host: "127.0.0.1",
      port,
      secure: false,
      auth: { user: "u@example.com", pass: "bridge-password" },
      connectionTimeout: 3_000,
      greetingTimeout: 3_000,
      socketTimeout: 3_000,
      tls: tlsOptionsFor("127.0.0.1"),
    });
    await expect(smtp.verifyConnection()).rejects.toThrow();
    expect(seen.some((l) => /^AUTH/i.test(l))).toBe(false);
  });
});
