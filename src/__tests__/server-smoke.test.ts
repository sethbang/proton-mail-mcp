/**
 * End-to-end smoke test for the MCP server surface.
 *
 * Every other test file exercises a service module in isolation. This one
 * spawns the built server as a real child process, speaks MCP over stdio, and
 * asserts on what a client actually sees. It exists to guard the SDK v2
 * migration: `npm run build && npm test` passing tells you nothing about
 * whether 31 tool registrations survived a schema-library change, and the
 * failure mode that matters most — losing `.describe()` field descriptions
 * during Zod-to-JSON-Schema conversion — degrades every tool call without
 * breaking a single type.
 *
 * No network: `tools/list` never reaches SMTP or IMAP, and both hosts point at
 * a closed local port so the non-fatal startup verification fails fast
 * (ECONNREFUSED) instead of burning the connection timeout.
 */

import { describe, it, expect, beforeAll, afterAll } from "vitest";
import { StdioClientTransport } from "@modelcontextprotocol/client/stdio";
import { Client } from "@modelcontextprotocol/client";
import type { Tool } from "@modelcontextprotocol/client";
import * as fs from "node:fs";
import * as net from "node:net";
import * as os from "node:os";
import * as path from "node:path";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const PROJECT_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const SERVER_ENTRY = path.join(PROJECT_ROOT, "build", "index.js");

/** Spawn timeout per connection — generous for cold CI runners (local: ~300ms). */
const SPAWN_TIMEOUT_MS = 20_000;

/** Tools registered with no env gating at all. */
const DEFAULT_TOOLS = [
  "check_connection",
  "send_email",
  "reply_email",
  "reply_all_email",
  "forward_email",
  "list_folders",
  "list_messages",
  "read_message",
  "list_attachments",
  "download_attachment",
  "search_messages",
  "move_message",
  "delete_message",
  "update_message_flags",
  "get_thread",
  "mark_all_read",
  "save_draft",
  "send_draft",
  "bulk_move",
  "bulk_delete",
  "bulk_update_flags",
  "create_folder",
  "create_label",
  "rename_folder",
  "delete_folder",
  "update_message_labels",
  "bulk_update_labels",
  "count_messages",
  "folder_stats",
  "top_senders",
  "move_thread",
  "delete_thread",
  "flag_thread",
] as const;

/** The subset that survives READONLY=true — nothing here mutates a mailbox. */
const READONLY_MODE_TOOLS = [
  "check_connection",
  "list_folders",
  "list_messages",
  "read_message",
  "list_attachments",
  "download_attachment",
  "search_messages",
  "get_thread",
  "count_messages",
  "folder_stats",
  "top_senders",
] as const;

/**
 * Tools that advertise `readOnlyHint: true` — no side effects *anywhere*, not
 * just in the mailbox.
 *
 * Deliberately not the same list as READONLY_MODE_TOOLS. READONLY gates mailbox
 * mutation; `readOnlyHint` is a stronger claim to the client.
 * `download_attachment` passes the first bar and fails the second: it never
 * touches the mailbox, but it can write bytes to disk via `saveTo` — see commit
 * 35b3035. Any future tool that is mailbox-safe but touches the filesystem,
 * network, or clock belongs in the first list and not this one.
 */
const SIDE_EFFECT_FREE_TOOLS = [
  "check_connection",
  "list_folders",
  "list_messages",
  "read_message",
  "list_attachments",
  "search_messages",
  "get_thread",
  "count_messages",
  "folder_stats",
  "top_senders",
] as const;

/**
 * Every nested (non-top-level) parameter that carries `.describe()` text today.
 *
 * The list is short because `searchCriteriaSchema` documents only two of its
 * fourteen fields — a pre-existing authoring gap (60 nested params have no
 * description), not conversion loss. Pinning the exact set means the migration
 * canary covers nested schemas too: JSON Schema conversion can drop
 * descriptions inside `items` / nested `properties` while leaving top-level
 * ones intact, and a top-level-only assertion would sail right past that.
 */
const DESCRIBED_NESTED_PARAMS = [
  "bulk_delete.match.attachmentName",
  "bulk_delete.match.attachmentType",
  "bulk_move.match.attachmentName",
  "bulk_move.match.attachmentType",
  "bulk_update_flags.match.attachmentName",
  "bulk_update_flags.match.attachmentType",
  "bulk_update_labels.match.attachmentName",
  "bulk_update_labels.match.attachmentType",
  "count_messages.match.attachmentName",
  "count_messages.match.attachmentType",
  "save_draft.attachments[].content",
  "save_draft.attachments[].contentType",
  "save_draft.attachments[].filename",
  "save_draft.attachments[].path",
  "send_draft.threadWith.folder",
  "send_draft.threadWith.uid",
  "send_email.attachments[].content",
  "send_email.attachments[].contentType",
  "send_email.attachments[].filename",
  "send_email.attachments[].path",
] as const;

type JsonSchemaNode = {
  description?: string;
  properties?: Record<string, JsonSchemaNode>;
  items?: JsonSchemaNode;
};

/** Collect dotted paths of every described parameter below the top level. */
function describedNestedParams(tools: Tool[]): string[] {
  const found: string[] = [];
  const walk = (node: JsonSchemaNode | undefined, pathStr: string, depth: number): void => {
    if (!node || typeof node !== "object") return;
    for (const [name, child] of Object.entries(node.properties ?? {})) {
      const childPath = `${pathStr}.${name}`;
      if (depth > 0 && child?.description) found.push(childPath);
      walk(child, childPath, depth + 1);
      if (child?.items) walk(child.items, `${childPath}[]`, depth + 1);
    }
  };
  for (const tool of tools) walk(tool.inputSchema as JsonSchemaNode, tool.name, 0);
  return found.sort();
}

type ClientOptions = ConstructorParameters<typeof Client>[1];

/**
 * Connect a real MCP client to a freshly spawned server and report both the
 * era the connection negotiated and the tools it sees.
 *
 * The credentials are fake by design; nothing in `tools/list` authenticates.
 */
async function connectAndList(
  clientOptions?: ClientOptions,
  extraEnv: Record<string, string> = {},
): Promise<{
  era: string | undefined;
  tools: Tool[];
  serverVersion: { name: string; version: string; title?: string } | undefined;
  instructions: string | undefined;
}> {
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [SERVER_ENTRY],
    env: {
      PATH: process.env.PATH ?? "",
      PROTONMAIL_USERNAME: "smoke@example.com",
      PROTONMAIL_PASSWORD: "smoke-password",
      // Port 1 on loopback refuses immediately, so the non-fatal SMTP
      // verifyConnection() in main() fails in milliseconds rather than
      // waiting out connectionTimeout (30s).
      PROTONMAIL_HOST: "127.0.0.1",
      PROTONMAIL_PORT: "1",
      IMAP_HOST: "127.0.0.1",
      IMAP_PORT: "1",
      ...extraEnv,
    },
    stderr: "pipe",
  });

  const client = new Client({ name: "server-smoke-test", version: "0.0.0" }, clientOptions);
  try {
    await client.connect(transport);
    const { tools } = await client.listTools();
    return {
      era: client.getProtocolEra(),
      tools,
      serverVersion: client.getServerVersion(),
      instructions: client.getInstructions(),
    };
  } finally {
    await client.close();
  }
}

/** Tools as seen by a default client, which negotiates the 2025 era. */
async function listTools(extraEnv: Record<string, string> = {}): Promise<Tool[]> {
  return (await connectAndList(undefined, extraEnv)).tools;
}

describe("MCP server surface (stdio, end-to-end)", () => {
  beforeAll(() => {
    if (!fs.existsSync(SERVER_ENTRY)) {
      throw new Error(`Missing ${SERVER_ENTRY}. Run \`npm run build\` before \`npm test\`.`);
    }
  });

  describe("default registration", () => {
    let tools: Tool[];

    beforeAll(async () => {
      tools = await listTools();
    }, SPAWN_TIMEOUT_MS);

    it("registers exactly the expected tools", () => {
      expect(tools.map((t) => t.name).sort()).toEqual([...DEFAULT_TOOLS].sort());
    });

    it("does not register empty_folder unless opted in", () => {
      expect(tools.some((t) => t.name === "empty_folder")).toBe(false);
    });

    it("gives every tool a description and an object input schema", () => {
      for (const tool of tools) {
        expect(tool.description, `${tool.name} has no description`).toBeTruthy();
        expect(tool.inputSchema?.type, `${tool.name} input schema is not an object`).toBe("object");
      }
    });

    /**
     * The migration canary. A Zod below 4.2.0 (or a schema authored by a
     * different Zod instance than the one converting it) silently drops
     * `.describe()` text during JSON Schema conversion — the build passes, the
     * server starts, and every tool call gets worse. Asserting the invariant
     * directly is what makes that visible.
     */
    it("preserves .describe() text on every top-level parameter", () => {
      const undescribed: string[] = [];
      for (const tool of tools) {
        const properties = (tool.inputSchema?.properties ?? {}) as Record<string, { description?: string }>;
        for (const [name, schema] of Object.entries(properties)) {
          if (!schema?.description) undescribed.push(`${tool.name}.${name}`);
        }
      }
      expect(undescribed).toEqual([]);
    });

    /**
     * Same canary, one level down. Conversion can preserve top-level
     * descriptions while dropping the ones inside `items` and nested
     * `properties`, so this pins the exact set rather than a count.
     */
    it("preserves .describe() text on nested parameters", () => {
      expect(describedNestedParams(tools)).toEqual([...DESCRIBED_NESTED_PARAMS].sort());
    });

    it("preserves annotations and required fields on send_email", () => {
      const send = tools.find((t) => t.name === "send_email");
      expect(send?.annotations).toMatchObject({
        readOnlyHint: false,
        destructiveHint: false,
        idempotentHint: false,
      });
      expect(send?.inputSchema?.required).toEqual(["to", "subject"]);
      expect(send?.inputSchema?.properties?.to).toMatchObject({
        description: expect.stringContaining("Recipient email address"),
      });
    });

    it("marks side-effect-free tools with readOnlyHint", () => {
      for (const name of SIDE_EFFECT_FREE_TOOLS) {
        const tool = tools.find((t) => t.name === name);
        expect(tool?.annotations?.readOnlyHint, `${name} is not annotated readOnlyHint`).toBe(true);
      }
    });

    it("gives every tool a title and an explicit openWorldHint", () => {
      for (const tool of tools) {
        expect(tool.title, `${tool.name} has no title`).toBeTruthy();
        expect(typeof tool.annotations?.openWorldHint, `${tool.name} has no openWorldHint`).toBe("boolean");
      }
      // Only the tools that put mail in front of other people reach outside the mailbox.
      expect(
        tools
          .filter((t) => t.annotations?.openWorldHint)
          .map((t) => t.name)
          .sort(),
      ).toEqual(["forward_email", "reply_all_email", "reply_email", "send_draft", "send_email"]);
    });

    it("marks every tool that removes or relocates mail as destructive", () => {
      for (const name of [
        "delete_message",
        "bulk_delete",
        "delete_thread",
        "delete_folder",
        "move_message",
        "bulk_move",
      ]) {
        const tool = tools.find((t) => t.name === name);
        expect(tool?.annotations?.destructiveHint, `${name} is not annotated destructiveHint`).toBe(true);
      }
    });

    it("withholds readOnlyHint from download_attachment, which can write to disk", () => {
      const tool = tools.find((t) => t.name === "download_attachment");
      expect(tool?.annotations?.readOnlyHint).toBe(false);
    });
  });

  describe("READONLY=true", () => {
    it(
      "registers only non-mutating tools",
      async () => {
        const tools = await listTools({ READONLY: "true" });
        expect(tools.map((t) => t.name).sort()).toEqual([...READONLY_MODE_TOOLS].sort());
      },
      SPAWN_TIMEOUT_MS,
    );
  });

  describe("ALLOW_EMPTY_FOLDER=true", () => {
    it(
      "adds empty_folder to the default set",
      async () => {
        const tools = await listTools({ ALLOW_EMPTY_FOLDER: "true" });
        expect(tools.map((t) => t.name).sort()).toEqual([...DEFAULT_TOOLS, "empty_folder"].sort());
      },
      SPAWN_TIMEOUT_MS,
    );

    it(
      "stays disabled under READONLY",
      async () => {
        const tools = await listTools({ ALLOW_EMPTY_FOLDER: "true", READONLY: "true" });
        expect(tools.some((t) => t.name === "empty_folder")).toBe(false);
      },
      SPAWN_TIMEOUT_MS,
    );
  });

  /**
   * `serveStdio` decides the protocol era once per connection, and its default
   * (`legacy: 'serve'`) answers both eras from the same factory. These are the
   * assertions that would catch someone passing `{ legacy: 'reject' }`, which
   * would silently cut off every client that has not adopted 2026-07-28.
   *
   * The tool surface is asserted on both paths deliberately: a server can
   * negotiate an era correctly and still serve a different set of tools on it.
   */
  describe("server identity", () => {
    const pkg = JSON.parse(fs.readFileSync(path.join(PROJECT_ROOT, "package.json"), "utf8"));

    it(
      "reports package.json's version and sends instructions on both eras",
      async () => {
        const pinned: ClientOptions = { versionNegotiation: { mode: { pin: "2026-07-28" } } };
        for (const opts of [undefined, pinned]) {
          const { serverVersion, instructions } = await connectAndList(opts);
          expect(serverVersion).toMatchObject({ name: "proton-mail-mcp", version: pkg.version });
          expect(instructions).toContain("check_connection");
          expect(instructions).toContain("UIDs are per-folder");
        }
      },
      SPAWN_TIMEOUT_MS * 2,
    );

    it(
      "tells the model when it is read-only",
      async () => {
        const { instructions } = await connectAndList(undefined, { READONLY: "true" });
        expect(instructions).toContain("READONLY mode");
      },
      SPAWN_TIMEOUT_MS,
    );

    it("keeps server.json and manifest.json versions in step with package.json", () => {
      const serverJson = JSON.parse(fs.readFileSync(path.join(PROJECT_ROOT, "server.json"), "utf8"));
      const manifest = JSON.parse(fs.readFileSync(path.join(PROJECT_ROOT, "manifest.json"), "utf8"));
      expect(serverJson.version).toBe(pkg.version);
      expect(serverJson.packages[0].version).toBe(pkg.version);
      expect(manifest.version).toBe(pkg.version);
    });

    /**
     * The MCP Bundle's manifest is a second, hand-written description of the
     * server. Pin it to the real one so the two can't drift.
     */
    it("lists the default tool set in manifest.json", () => {
      const manifest = JSON.parse(fs.readFileSync(path.join(PROJECT_ROOT, "manifest.json"), "utf8"));
      expect(manifest.tools.map((t: { name: string }) => t.name).sort()).toEqual([...DEFAULT_TOOLS].sort());
    });

    it("maps manifest.json settings only onto variables the server documents", () => {
      const manifest = JSON.parse(fs.readFileSync(path.join(PROJECT_ROOT, "manifest.json"), "utf8"));
      const serverJson = JSON.parse(fs.readFileSync(path.join(PROJECT_ROOT, "server.json"), "utf8"));
      const documented = new Set(serverJson.packages[0].environmentVariables.map((v: { name: string }) => v.name));
      const env: Record<string, string> = manifest.server.mcp_config.env;
      for (const [name, value] of Object.entries(env)) {
        expect(documented.has(name), `${name} is not in server.json`).toBe(true);
        const key = /^\$\{user_config\.(\w+)\}$/.exec(value)?.[1];
        expect(key && manifest.user_config[key], `${name} maps to unknown setting ${value}`).toBeTruthy();
        // An optional setting without a default reaches the server as the literal placeholder.
        const setting = manifest.user_config[key!];
        expect(setting.required || setting.default !== undefined, `${key} needs a default`).toBe(true);
      }
    });
  });

  describe("protocol era negotiation", () => {
    it(
      "serves the 2025 era to a default client",
      async () => {
        const { era, tools } = await connectAndList();
        expect(era).toBe("legacy");
        expect(tools).toHaveLength(DEFAULT_TOOLS.length);
      },
      SPAWN_TIMEOUT_MS,
    );

    it(
      "serves the 2026-07-28 era to a client pinned to it",
      async () => {
        const { era, tools } = await connectAndList({ versionNegotiation: { mode: { pin: "2026-07-28" } } });
        expect(era).toBe("modern");
        expect(tools).toHaveLength(DEFAULT_TOOLS.length);
      },
      SPAWN_TIMEOUT_MS,
    );

    it(
      "negotiates the modern era when a client probes with mode auto",
      async () => {
        const { era } = await connectAndList({ versionNegotiation: { mode: "auto" } });
        expect(era).toBe("modern");
      },
      SPAWN_TIMEOUT_MS,
    );

    it(
      "exposes an identical tool surface on both eras",
      async () => {
        const legacy = await connectAndList();
        const modern = await connectAndList({ versionNegotiation: { mode: { pin: "2026-07-28" } } });
        expect(legacy.era).toBe("legacy");
        expect(modern.era).toBe("modern");
        expect(modern.tools.map((t) => t.name).sort()).toEqual(legacy.tools.map((t) => t.name).sort());
      },
      SPAWN_TIMEOUT_MS,
    );
  });

  /**
   * Everything above only *lists* tools. A server can list perfectly and still
   * leave a tools/call hanging — which is exactly the failure a user hit with
   * no test to catch it. These call a real tool against mail endpoints that
   * fail in specific ways and assert the call settles, quickly, with an
   * actionable message.
   */
  describe("tool calls against broken mail endpoints", () => {
    const sockets = new Set<net.Socket>();
    let silentServer: net.Server;
    let silentPort: number;
    let closedPort: number;

    beforeAll(async () => {
      // Accepts connections and never writes a byte: the port-squatter case.
      silentServer = net.createServer((socket) => {
        sockets.add(socket);
        socket.on("error", () => {});
      });
      await new Promise<void>((r) => silentServer.listen(0, "127.0.0.1", r));
      silentPort = (silentServer.address() as net.AddressInfo).port;

      // Bind and release an ephemeral port so nothing is listening on it.
      const tmp = net.createServer();
      await new Promise<void>((r) => tmp.listen(0, "127.0.0.1", r));
      closedPort = (tmp.address() as net.AddressInfo).port;
      await new Promise((r) => tmp.close(r));
    });

    afterAll(async () => {
      for (const s of sockets) s.destroy();
      await new Promise((r) => silentServer.close(r));
    });

    async function callTool(
      name: string,
      env: Record<string, string>,
      clientOptions?: ClientOptions,
      args: Record<string, unknown> = {},
    ): Promise<{ text: string; isError: boolean; ms: number }> {
      const transport = new StdioClientTransport({
        command: process.execPath,
        args: [SERVER_ENTRY],
        env: {
          PATH: process.env.PATH ?? "",
          PROTONMAIL_USERNAME: "smoke@example.com",
          PROTONMAIL_PASSWORD: "smoke-password",
          PROTONMAIL_HOST: "127.0.0.1",
          PROTONMAIL_PORT: String(closedPort),
          IMAP_HOST: "127.0.0.1",
          IMAP_PORT: String(closedPort),
          ...env,
        },
        stderr: "pipe",
      });
      const client = new Client({ name: "server-smoke-test", version: "0.0.0" }, clientOptions);
      try {
        await client.connect(transport);
        const t0 = Date.now();
        const result = await client.callTool({ name, arguments: args }, undefined, { timeout: 60_000 });
        const content = (result.content ?? []) as Array<{ type: string; text?: string }>;
        return {
          text: content.map((c) => c.text ?? "").join("\n"),
          isError: result.isError === true,
          ms: Date.now() - t0,
        };
      } finally {
        await client.close();
      }
    }

    // QA 2026-11-25 #18: every permanent delete needs confirm, and the refusal
    // comes before any mail-server contact (the IMAP port here is closed, so
    // reaching it would read as a connection error instead).
    for (const [tool, args] of [
      ["delete_message", { uid: 1, permanent: true }],
      ["delete_thread", { messageId: "<x@example.com>", permanent: true }],
      ["bulk_delete", { uids: [1], permanent: true }],
    ] as const) {
      it(
        `${tool} refuses a permanent delete without confirm`,
        async () => {
          const { text, isError } = await callTool(tool, {}, undefined, args);
          expect(isError).toBe(true);
          expect(text).toContain("Refusing to permanently expunge without confirmation");
          expect(text).toContain("confirm: true");
        },
        SPAWN_TIMEOUT_MS,
      );
    }

    it(
      "bulk_move from All Mail is capped before touching the mail server",
      async () => {
        const uids = Array.from({ length: 101 }, (_, i) => i + 1);
        const r = await callTool("bulk_move", {}, undefined, { folder: "All Mail", uids, destination: "Archive" });
        expect(r.isError).toBe(true);
        expect(r.text).toMatch(/at most 100 per call/);
      },
      SPAWN_TIMEOUT_MS,
    );

    // QA 2026-11-30: the dry run showed neither From (fromName) nor Reply-To.
    it(
      "send_email dryRun shows From and Reply-To",
      async () => {
        const r = await callTool("send_email", {}, undefined, {
          to: "smoke@example.com",
          subject: "s",
          body: "Hello there",
          fromName: "Alert Ops",
          replyTo: "ops@example.com",
          dryRun: true,
        });
        expect(r.isError).toBeFalsy();
        expect(r.text).toContain("From: Alert Ops <");
        expect(r.text).toContain("Reply-To: ops@example.com");
        expect(r.text).toContain("Your text (first 300 chars): Hello there");
        expect(r.text).toContain("Attachments: none");
      },
      SPAWN_TIMEOUT_MS * 2,
    );

    it(
      "send_email dryRun previews a markdownBody as sent, links stripped by the sanitizer",
      async () => {
        const r = await callTool("send_email", {}, undefined, {
          to: "smoke@example.com",
          subject: "s",
          markdownBody: "**Hello** [there](javascript:alert(1))",
          dryRun: true,
        });
        expect(r.isError).toBeFalsy();
        expect(r.text).toContain("Your text (first 300 chars): Hello there");
        expect(r.text).not.toContain("javascript");
      },
      SPAWN_TIMEOUT_MS * 2,
    );

    // QA 2026-11-30: a case-variant address in To and CC was delivered twice.
    it(
      "send_email dryRun dedupes recipients across To/CC/BCC",
      async () => {
        const r = await callTool("send_email", {}, undefined, {
          to: "smoke@example.com",
          cc: "SMOKE@example.com, b@example.com",
          bcc: "B@example.com, smoke+bcc@example.com",
          subject: "s",
          body: "x",
          dryRun: true,
        });
        expect(r.isError).toBeFalsy();
        expect(r.text).toContain("  CC: b@example.com\n");
        expect(r.text).toContain("  BCC: smoke+bcc@example.com (hidden");
        expect(r.text).toContain("Note: 2 duplicate addresses already in an earlier header are left out");
      },
      SPAWN_TIMEOUT_MS * 2,
    );

    // QA 2026-11-30: backslash-quoted attributes slipped a remote image past the sanitizer.
    it(
      "send_email refuses HTML whose attribute quotes are JSON-double-encoded",
      async () => {
        const base = { to: "smoke@example.com", subject: "s", isHtml: true, dryRun: true };
        const bad = await callTool("send_email", {}, undefined, {
          ...base,
          body: '<p>Hi</p><img src=\\"https://example.com/b.png\\"><a href=\\"https://example.com\\">x</a>',
        });
        expect(bad.isError).toBe(true);
        expect(bad.text).toMatch(/double-encoded/);
        const good = await callTool("send_email", {}, undefined, {
          ...base,
          body: '<p>Hi</p><a href="https://example.com">x</a> and a literal \\" in text',
        });
        expect(good.isError).toBeFalsy();
      },
      SPAWN_TIMEOUT_MS * 2,
    );

    // QA 2026-11-27: the dry run skipped the attachment checks a live send runs.
    it(
      "send_email dryRun checks attachment paths like a live send",
      async () => {
        const dir = fs.mkdtempSync(path.join(os.tmpdir(), "pmm-attach-smoke-"));
        try {
          fs.writeFileSync(path.join(dir, "ok.txt"), "hello");
          const env = { ALLOW_FILE_ATTACH_DIR: dir };
          const base = { to: "smoke@example.com", subject: "s", body: "b", dryRun: true };
          const escape = await callTool("send_email", env, undefined, { ...base, attachments: [{ path: "../x" }] });
          expect(escape.isError).toBe(true);
          expect(escape.text).toMatch(/Dry run stopped: .*escapes/);
          const missing = await callTool("send_email", env, undefined, {
            ...base,
            attachments: [{ path: "nope.txt" }],
          });
          expect(missing.text).toMatch(/No file "nope.txt"/);
          const good = await callTool("send_email", env, undefined, { ...base, attachments: [{ path: "ok.txt" }] });
          expect(good.text).toContain("ok.txt (5 bytes)");
        } finally {
          fs.rmSync(dir, { recursive: true, force: true });
        }
      },
      SPAWN_TIMEOUT_MS * 3,
    );

    for (const [era, options] of [
      ["2025", undefined],
      ["2026-07-28", { versionNegotiation: { mode: { pin: "2026-07-28" as const } } }],
    ] as const) {
      it(
        `answers a refused IMAP port immediately, pointing at doctor (${era} era)`,
        async () => {
          const { text, isError, ms } = await callTool("list_folders", {}, options);
          expect(isError).toBe(true);
          expect(ms).toBeLessThan(5_000);
          expect(text).toContain(`IMAP 127.0.0.1:${closedPort}`);
          expect(text).toContain("check_connection tool");
          expect(text).toContain("proton-mail-mcp doctor");
        },
        SPAWN_TIMEOUT_MS,
      );
    }

    it("answers within the loopback greeting timeout when the port never greets", async () => {
      const { text, isError, ms } = await callTool("list_folders", { IMAP_PORT: String(silentPort) });
      expect(isError).toBe(true);
      // Loopback greetingTimeout is 10s (config.ts); the old 30s+300s path would blow this.
      expect(ms).toBeLessThan(15_000);
      expect(text).toContain("never sent a greeting");
    }, 30_000);

    it("check_connection reports the refused ports", async () => {
      const { text, isError } = await callTool("check_connection", {});
      expect(isError).toBe(true);
      expect(text).toContain(`IMAP  127.0.0.1:${closedPort}`);
      expect(text).toContain(`SMTP  127.0.0.1:${closedPort}`);
      expect(text).toContain("connection refused");
    }, 30_000);
  });

  describe("migrate CLI", () => {
    it("runs as a subcommand without credentials, reading only the given file", () => {
      const dir = fs.mkdtempSync(path.join(os.tmpdir(), "pmm-migrate-cli-"));
      try {
        const file = path.join(dir, "mcp.json");
        fs.writeFileSync(
          file,
          JSON.stringify({ mcpServers: { pm: { command: "npx", args: ["-y", "proton-mail-mcp"], env: {} } } }),
        );
        const r = spawnSync(process.execPath, [SERVER_ENTRY, "migrate", "--config", file], {
          env: { PATH: process.env.PATH ?? "" },
          encoding: "utf8",
          timeout: 30_000,
        });
        expect(r.status).toBe(0);
        expect(r.stdout).toContain("PROTONMAIL_HOST isn't set");
      } finally {
        fs.rmSync(dir, { recursive: true, force: true });
      }
    });
  });

  describe("doctor CLI", () => {
    function doctor(args: string[], env: Record<string, string>) {
      return spawnSync(process.execPath, [SERVER_ENTRY, "doctor", ...args], {
        env: { PATH: process.env.PATH ?? "", ...env },
        encoding: "utf8",
        timeout: 30_000,
      });
    }

    it("runs without credentials and says what is missing, instead of exiting at startup", () => {
      const r = doctor(["--no-scan"], { IMAP_PORT: "1", PROTONMAIL_HOST: "127.0.0.1", PROTONMAIL_PORT: "1" });
      expect(r.status).toBe(1);
      expect(r.stdout).toContain("PROTONMAIL_USERNAME is not set");
      expect(r.stdout).toContain("no password set");
    });

    it("prints a parseable config with the password redacted", () => {
      const r = doctor(["--no-scan", "--print-config"], {
        PROTONMAIL_USERNAME: "smoke@example.com",
        PROTONMAIL_PASSWORD: "super-secret-value",
        PROTONMAIL_HOST: "127.0.0.1",
        PROTONMAIL_PORT: "1",
        IMAP_PORT: "1",
      });
      expect(r.stdout).not.toContain("super-secret-value");
      const lines = r.stdout.split("\n");
      const single = lines[lines.indexOf("Single server (forms with a 'paste config' box):") + 1];
      const parsed = JSON.parse(single);
      expect(parsed.args).toEqual([fs.realpathSync(SERVER_ENTRY)]);
      expect(parsed.env.PROTONMAIL_PASSWORD).toBe("REPLACE_WITH_BRIDGE_PASSWORD");
      expect(single).toMatch(/^[\x00-\x7F]*$/);
    });

    it("rejects unknown options", () => {
      const r = doctor(["--bogus"], {});
      expect(r.status).toBe(2);
      expect(r.stderr).toContain("Unknown option");
    });
  });
});
