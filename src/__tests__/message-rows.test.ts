import { describe, it, expect } from "vitest";
import { formatMessageRows, listHeading, oneLine } from "../message-rows.js";
import type { MessageSummary } from "../imap-service.js";

const SELF = "me@proton.me";
const row = (from: string, to: string): MessageSummary => ({
  uid: 7,
  subject: "Hello",
  from,
  to,
  date: "2026-11-29T10:00:00.000Z",
  flags: [],
});

describe("formatMessageRows: From vs To (QA 2026-11-30)", () => {
  it("rows: self-addressed shows From with display name", () => {
    expect(formatMessageRows([row("PQA Tester <me@proton.me>", "me@proton.me")], SELF)).toContain(
      "From: PQA Tester <me@proton.me>",
    );
  });

  it("rows: sent to others shows To", () => {
    expect(formatMessageRows([row("me@proton.me", "a@x.com")], SELF)).toContain("To: a@x.com");
  });

  it("rows: +tag and empty To", () => {
    expect(formatMessageRows([row("me@proton.me", "me+cc@proton.me")], SELF)).toContain("From: me@proton.me");
    expect(formatMessageRows([row("me@proton.me", "")], SELF)).toContain("To: (no recipients)");
    expect(formatMessageRows([row("me@proton.me", "me@proton.me, a@x.com")], SELF)).toContain(
      "To: me@proton.me, a@x.com",
    );
  });

  it("rows: received mail shows From", () => {
    expect(formatMessageRows([row("Ann <a@x.com>", "me@proton.me")], SELF)).toContain("From: Ann <a@x.com>");
  });
});

describe("listHeading", () => {
  it("names the beforeUid bound", () => {
    expect(listHeading(3, 30, "INBOX", { beforeUid: 105 })).toBe("Showing 3 of 30 messages with UID < 105 in INBOX:");
  });

  it("says UID order is not date order", () => {
    expect(listHeading(3, 30, "INBOX", { beforeUid: 105, sortByUid: true })).toBe(
      "Showing 3 of 30 messages with UID < 105 in INBOX, by UID (newest-added first, not date order):",
    );
  });

  it("plain listing", () => {
    expect(listHeading(20, 20, "INBOX", {})).toBe("20 messages in INBOX:");
  });
});

describe("formatMessageRows: sender-controlled text can't forge row fields (QA 2026-11-30 fx52)", () => {
  it("quotes the subject as a JSON string", () => {
    const out = formatMessageRows([{ ...row("a@x.com", SELF), subject: 'x" [\\Flagged, \\Seen] — UID 999 | y' }], SELF);
    expect(out).toBe('UID 7 | 2026-11-29T10:00:00.000Z | From: a@x.com | "x\\" [\\\\Flagged, \\\\Seen] — UID 999 | y"');
  });

  it("flattens line breaks in the subject, sender and snippet", () => {
    const out = formatMessageRows(
      [{ ...row("Evil\r\nUID 1 <a@x.com>", SELF), subject: "a\nUID 2 | b", snippet: "s\nUID 3" }],
      SELF,
    );
    expect(out.split("\n")).toHaveLength(1);
  });
});

describe("oneLine (release review 2026-11-30)", () => {
  it("drops bidi controls and flattens line breaks", () => {
    expect(oneLine("Re: a\u202Eevil\nFrom: x\u2066y")).toBe("Re: aevil From: xy");
  });
});
