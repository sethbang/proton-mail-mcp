/**
 * Every reply line the server writes on stdio must contain only well-formed
 * strings (no lone surrogates). A second MCP client on the Python SDK lost a
 * tool result because pydantic-core rejects "\ud83d" without a low half.
 *
 * Why not just JSON.parse the line: JSON.parse accepts lone surrogates (so do
 * Node clients and Claude Desktop), so a successful parse proves nothing.
 * Instead each line is parsed and every string in it, keys included, is
 * checked with isWellFormed().
 */
import { describe, it, expect, beforeAll } from "vitest";
import { spawn } from "node:child_process";
import * as net from "node:net";
import * as path from "node:path";
import { fileURLToPath } from "node:url";

const SERVER_ENTRY = path.join(path.dirname(fileURLToPath(import.meta.url)), "../..", "build", "index.js");
const LONE_HIGH = "\ud83d";
const LONE_LOW = "\ude00";

function allStrings(value: unknown, out: string[] = []): string[] {
  if (typeof value === "string") out.push(value);
  else if (Array.isArray(value)) value.forEach((v) => allStrings(v, out));
  else if (value && typeof value === "object") {
    for (const [k, v] of Object.entries(value)) {
      out.push(k);
      allStrings(v, out);
    }
  }
  return out;
}

let closedPort = 0;
beforeAll(async () => {
  const srv = net.createServer();
  await new Promise<void>((r) => srv.listen(0, "127.0.0.1", () => r()));
  closedPort = (srv.address() as net.AddressInfo).port;
  await new Promise<void>((r) => srv.close(() => r()));
});

/** Run the server, send these requests one per line, and return every stdout line once all have answers. */
async function rawExchange(requests: Array<{ id: number; method: string; params: unknown }>): Promise<string[]> {
  const child = spawn(process.execPath, [SERVER_ENTRY], {
    env: {
      PATH: process.env.PATH ?? "",
      PROTONMAIL_USERNAME: "smoke@example.com",
      PROTONMAIL_PASSWORD: "smoke-password",
      PROTONMAIL_HOST: "127.0.0.1",
      PROTONMAIL_PORT: String(closedPort),
      IMAP_HOST: "127.0.0.1",
      IMAP_PORT: String(closedPort),
    },
    stdio: ["pipe", "pipe", "ignore"],
  });
  const lines: string[] = [];
  let buf = "";
  const pending = new Set(requests.map((r) => r.id));
  const done = new Promise<void>((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error(`no reply to ${[...pending].join(", ")}`)), 30_000);
    child.stdout.setEncoding("utf8");
    child.stdout.on("data", (chunk: string) => {
      buf += chunk;
      let nl;
      while ((nl = buf.indexOf("\n")) !== -1) {
        const line = buf.slice(0, nl);
        buf = buf.slice(nl + 1);
        if (!line.trim()) continue;
        lines.push(line);
        const id = (JSON.parse(line) as { id?: number }).id;
        if (id !== undefined) pending.delete(id);
        if (!pending.size) {
          clearTimeout(timer);
          resolve();
        }
      }
    });
  });
  const write = (msg: unknown) => child.stdin.write(JSON.stringify(msg) + "\n");
  write({
    jsonrpc: "2.0",
    id: 0,
    method: "initialize",
    params: { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "wellformed-test", version: "0" } },
  });
  pending.add(0);
  write({ jsonrpc: "2.0", method: "notifications/initialized" });
  for (const r of requests) write({ jsonrpc: "2.0", ...r });
  try {
    await done;
  } finally {
    child.kill();
  }
  return lines;
}

describe("stdio replies are well-formed Unicode", () => {
  it("cleans lone surrogates echoed back in results and in errors", async () => {
    const lines = await rawExchange([
      {
        id: 1,
        method: "tools/call",
        params: {
          name: "send_email",
          arguments: {
            to: "smoke@example.com",
            subject: `cut ${LONE_HIGH} here and ${LONE_LOW} there`,
            body: `body ${LONE_HIGH}`,
            dryRun: true,
          },
        },
      },
      {
        id: 2,
        method: "tools/call",
        params: { name: "send_email", arguments: { to: `bad${LONE_HIGH}address`, subject: "s", body: "b" } },
      },
      { id: 3, method: "tools/list", params: {} },
    ]);
    const replies = lines.map((l) => JSON.parse(l) as { id?: number; result?: { content?: { text?: string }[] } });
    const dryRun = replies.find((r) => r.id === 1)?.result?.content?.[0]?.text ?? "";
    expect(dryRun).toContain("cut � here and � there");
    expect(replies.find((r) => r.id === 2)).toBeDefined();
    for (const [i, reply] of replies.entries()) {
      for (const s of allStrings(reply)) {
        expect(s.isWellFormed(), `line ${i}: ${JSON.stringify(s).slice(0, 120)}`).toBe(true);
      }
    }
  }, 60_000);
});
