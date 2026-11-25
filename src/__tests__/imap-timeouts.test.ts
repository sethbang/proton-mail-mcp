/**
 * Real-socket tests for how ImapService fails against a misbehaving server.
 *
 * imap-service.test.ts mocks imapflow wholesale, so it can't see the class of
 * bug these exist for: a tool call that never returns because the server on
 * the other end accepted the connection and then went quiet. Each case spins
 * up a throwaway `net.Server` on an ephemeral loopback port that misbehaves in
 * one specific way, and asserts the call *settles* — quickly, and with an
 * error the user can act on.
 *
 * The stall-after-login case is the one that motivated this file: imapflow's
 * default socketTimeout is 300s, so a Bridge that logs us in and then sits on
 * a command (e.g. mid-sync) would hang a tool call for five minutes.
 */

import { describe, it, expect, afterEach } from "vitest";
import * as net from "node:net";
import { ImapService } from "../imap-service.js";
import type { ImapConfig } from "../imap-service.js";
import { sanitizeErrorMessage } from "../validation.js";

type Mode = "silent" | "stall-after-login" | "reject-login";

/** Greeting without AUTH=PLAIN, so imapflow falls back to a single-line LOGIN. */
const GREETING = "* OK [CAPABILITY IMAP4rev1] Fake IMAP ready\r\n";

const servers: net.Server[] = [];
const sockets = new Set<net.Socket>();

async function fakeImap(mode: Mode): Promise<number> {
  const server = net.createServer((socket) => {
    sockets.add(socket);
    socket.on("close", () => sockets.delete(socket));
    socket.on("error", () => {});
    if (mode === "silent") return;
    socket.write(GREETING);
    let buf = "";
    socket.on("data", (chunk) => {
      buf += chunk.toString("utf8");
      let nl: number;
      while ((nl = buf.indexOf("\r\n")) !== -1) {
        const line = buf.slice(0, nl);
        buf = buf.slice(nl + 2);
        const [tag, rawCmd] = line.split(" ");
        const cmd = (rawCmd ?? "").toUpperCase();
        if (cmd === "CAPABILITY") {
          socket.write(`* CAPABILITY IMAP4rev1\r\n${tag} OK done\r\n`);
        } else if (cmd === "LOGIN") {
          socket.write(
            mode === "reject-login"
              ? `${tag} NO [AUTHENTICATIONFAILED] no such user\r\n`
              : `${tag} OK [CAPABILITY IMAP4rev1] logged in\r\n`,
          );
        } else if (cmd === "LOGOUT") {
          socket.end(`* BYE\r\n${tag} OK bye\r\n`);
        } else if (mode === "reject-login") {
          socket.write(`${tag} OK done\r\n`);
        }
        // stall-after-login: every other command is swallowed — no reply, ever.
      }
    });
  });
  servers.push(server);
  await new Promise<void>((resolve) => server.listen(0, "127.0.0.1", resolve));
  return (server.address() as net.AddressInfo).port;
}

afterEach(async () => {
  for (const s of sockets) s.destroy();
  sockets.clear();
  await Promise.all(servers.splice(0).map((s) => new Promise((r) => s.close(r))));
});

function service(port: number, overrides: Partial<ImapConfig> = {}): ImapService {
  return new ImapService({
    host: "127.0.0.1",
    port,
    secure: false,
    auth: { user: "probe@example.com", pass: "wrong" },
    connectionTimeout: 2_000,
    greetingTimeout: 500,
    socketTimeout: 500,
    ...overrides,
  });
}

/** Run `fn` and return the error it rejects with plus how long that took. */
async function settle(fn: () => Promise<unknown>): Promise<{ error: unknown; ms: number }> {
  const t0 = Date.now();
  try {
    await fn();
  } catch (error) {
    return { error, ms: Date.now() - t0 };
  }
  throw new Error("expected the call to reject");
}

describe("ImapService against a misbehaving server", () => {
  it("fails fast when the server accepts but never greets", async () => {
    const port = await fakeImap("silent");
    // Real configs keep greetingTimeout well under socketTimeout; mirror that so
    // the greeting timer, not the idle-socket timer, is the one that fires.
    const { error, ms } = await settle(() => service(port, { socketTimeout: 5_000 }).listFolders());
    expect(ms).toBeLessThan(3_000);
    const msg = sanitizeErrorMessage(error);
    expect(msg).toContain("never sent a greeting");
    expect(msg).toContain(`127.0.0.1:${port}`);
  }, 10_000);

  it("fails fast when the server logs us in and then stops answering", async () => {
    const port = await fakeImap("stall-after-login");
    const { error, ms } = await settle(() => service(port).listFolders());
    expect(ms).toBeLessThan(3_000);
    expect(sanitizeErrorMessage(error)).toMatch(/stopped responding|timed out/);
  }, 10_000);

  it("explains a rejected login in Bridge terms on loopback", async () => {
    const port = await fakeImap("reject-login");
    const { error } = await settle(() => service(port).listFolders());
    const msg = sanitizeErrorMessage(error);
    expect(msg).toContain("authentication failed");
    expect(msg).toContain(`IMAP 127.0.0.1:${port}`);
    expect(msg).toContain("Bridge password");
    // The credential itself must never leak into a client-visible message.
    expect(msg).not.toContain("wrong");
  }, 10_000);

  it("names doctor when nothing is listening on a loopback port", async () => {
    const port = await fakeImap("silent");
    await new Promise((r) => servers.pop()!.close(r));
    const { error, ms } = await settle(() => service(port).listFolders());
    expect(ms).toBeLessThan(3_000);
    const msg = sanitizeErrorMessage(error);
    expect(msg).toContain("connection refused");
    expect(msg).toContain("proton-mail-mcp doctor");
  }, 10_000);
});
