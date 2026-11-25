import { describe, it, expect } from "vitest";
import { prepareDraftForSending } from "../draft-message.js";

const draft = Buffer.from(
  [
    "From: me@pm.me",
    "To: Jane <jane@example.com>",
    "Bcc: secret@example.com,",
    " other-secret@example.com",
    "Subject: Hello",
    "Message-ID: <draft-1@pm.me>",
    "Date: Mon, 01 Jan 2024 00:00:00 +0000",
    "In-Reply-To: <orig@example.com>",
    "X-Pm-Internal-Id: abc123==",
    "X-Pm-Gluon-Id: 7f",
    "",
    "Body line",
    "Bcc: not a header, just body text",
    "",
  ].join("\r\n"),
);

describe("prepareDraftForSending", () => {
  const now = new Date("2026-11-25T12:00:00Z");
  const { source, messageId } = prepareDraftForSending(draft, "me@pm.me", now);
  const text = source.toString();
  const [head, body] = text.split("\r\n\r\n");

  it("removes the Bcc header, folded lines included, but not body text", () => {
    expect(head).not.toMatch(/secret/);
    expect(head).not.toMatch(/X-Pm-/i);
    expect(body).toContain("Bcc: not a header, just body text");
  });

  it("gives the message a fresh Message-ID and Date and keeps threading headers", () => {
    expect(messageId).toMatch(/^<[0-9a-f-]{36}@pm\.me>$/);
    expect(head).toContain(`Message-ID: ${messageId}`);
    expect(head).not.toContain("draft-1@pm.me");
    expect(head).toContain("Date: Wed, 25 Nov 2026 12:00:00 +0000");
    expect(head).toContain("In-Reply-To: <orig@example.com>");
    expect(head).toContain("To: Jane <jane@example.com>");
  });

  it("refuses source without a header/body separator", () => {
    expect(() => prepareDraftForSending(Buffer.from("To: a@b.c"), "me@pm.me")).toThrow(/separator/);
  });
});

describe("prepareDraftForSending with threadWith (QA 2026-11-27)", () => {
  it("replaces Bridge's leftover References with the original's threading", () => {
    const raw = Buffer.from(
      "From: me@pm.me\r\nTo: a@x.y\r\nReferences: <own@protonmail.internalid>\r\nSubject: Re: hi\r\n\r\nbody\r\n",
    );
    const { source } = prepareDraftForSending(raw, "me@pm.me", new Date(), {
      inReplyTo: "<orig@x.y>",
      references: ["<root@x.y>", "<orig@x.y>"],
    });
    const head = source.toString().split("\r\n\r\n")[0];
    expect(head).toContain("In-Reply-To: <orig@x.y>");
    expect(head).toContain("References: <root@x.y> <orig@x.y>");
    expect(head).not.toContain("protonmail.internalid");
  });
});

describe("prepareDraftForSending strips Bridge's internal reference (QA 2026-11-27)", () => {
  it("drops <id@protonmail.internalid> even without threadWith, keeping real references", () => {
    const raw = Buffer.from(
      "From: me@pm.me\r\nReferences: <own@protonmail.internalid> <real@x.y>\r\nSubject: s\r\n\r\nb\r\n",
    );
    const head = prepareDraftForSending(raw, "me@pm.me").source.toString().split("\r\n\r\n")[0];
    expect(head).toContain("References: <real@x.y>");
    expect(head).not.toContain("internalid");
    const only = Buffer.from("From: me@pm.me\r\nReferences: <own@protonmail.internalid>\r\nSubject: s\r\n\r\nb\r\n");
    expect(prepareDraftForSending(only, "me@pm.me").source.toString()).not.toMatch(/References:/);
  });
});
