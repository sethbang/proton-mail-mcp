import { describe, it, expect } from "vitest";
import {
  recipientsText,
  sendDryRunText,
  sendResultTokens,
  textPreview,
  type SendDryRunOptions,
} from "../send-preview.js";

const env = { restricted: false, account: "me@proton.me", maxAttachmentBytes: 25 * 1024 * 1024 };
const base: SendDryRunOptions = {
  label: "Email",
  from: "me@proton.me",
  to: "a@x.com",
  subject: "Hi",
  bodyChars: 10,
  isHtml: false,
  outbound: { external: ["a@x.com"], blocked: false },
};
const lines = (o: Partial<SendDryRunOptions>) => sendDryRunText({ ...base, ...o }, env).split("\n");

describe("sendDryRunText (QA 2026-11-30)", () => {
  it("sendDryRunText: from, reply-to, your text", () => {
    const out = lines({
      from: "Alert Ops <me@proton.me>",
      replyTo: "ops@x.com",
      ownText: "<p>Hello   there</p>",
      isHtml: true,
    });
    const from = out.indexOf("  From: Alert Ops <me@proton.me>");
    const to = out.indexOf("  To: a@x.com");
    const replyTo = out.findIndex((l) => l.startsWith("  Reply-To: ops@x.com"));
    // Proton rewrote even a +alias of the account's own address (QA 2026-11-30 Pace).
    expect(out[replyTo]).toMatch(/may be rewritten.*\[reply-to:rewritten\]/);
    const subject = out.indexOf("  Subject: Hi");
    const body = out.findIndex((l) => l.startsWith("  Body: "));
    const own = out.indexOf("  Your text (first 300 chars): Hello there");
    expect(from).toBeGreaterThan(0);
    expect(to).toBe(from + 1);
    expect(replyTo).toBeGreaterThan(subject);
    expect(own).toBe(body + 1);
  });

  it("omits Reply-To and your text when not given", () => {
    const out = lines({}).join("\n");
    expect(out).not.toContain("Reply-To:");
    expect(out).not.toContain("Your text");
  });

  it("sendDryRunText: attachments none", () => {
    expect(lines({})).toContain("  Attachments: none");
    expect(lines({ originalAttachments: 2 })).toContain(
      "  Attachments: none (the original has 2; name them in attachmentParts to include them)",
    );
    expect(lines({ attachmentList: [{ filename: "a.txt", bytes: 3 }] }).join("\n")).not.toContain("Attachments: none");
  });

  it("shows attachment names as the send will (QA 2026-11-30 fx52)", () => {
    expect(lines({ attachmentList: [{ filename: "../../evil.txt", bytes: 3 }] }).join("\n")).toContain(
      "  Attachments: evil.txt (3 bytes)",
    );
  });
});

describe("textPreview", () => {
  it("cuts at 300 chars and collapses whitespace", () => {
    const long = textPreview("a".repeat(400), false);
    expect(long.length).toBeLessThanOrEqual(301);
    expect(long.endsWith("…")).toBe(true);
    expect(textPreview("one\n\ntwo", false)).toBe("one two");
  });

  it("strips HTML", () => {
    expect(textPreview("<p>Hello <b>you</b></p>", true)).toBe("Hello you");
  });
});

describe("sendResultTokens (QA 2026-11-30 field test)", () => {
  it("puts smtp:accepted right after the Sent-copy state", () => {
    expect(sendResultTokens("pending", ["reply-to:pending"])).toEqual([
      "sent-copy:pending",
      "smtp:accepted",
      "reply-to:pending",
    ]);
    expect(sendResultTokens("verified", [])).toEqual(["sent-copy:verified", "smtp:accepted"]);
  });
});

describe("recipientsText (send_draft, QA 2026-11-30)", () => {
  it("separates CC and counts BCC like send_email", () => {
    expect(recipientsText("a@x.com", "b@x.com", "c@x.com, d@x.com")).toBe(
      "to a@x.com with CC to b@x.com and BCC to 2 recipients",
    );
    expect(recipientsText("a@x.com", undefined, "c@x.com")).toBe("to a@x.com and BCC to 1 recipient");
    expect(recipientsText("a@x.com", "", undefined)).toBe("to a@x.com");
  });
});

describe("sendDryRunText: draft headers stay on one line (release review 2026-11-30)", () => {
  it("flattens a subject or From that carries line breaks", () => {
    const out = sendDryRunText(
      { ...base, subject: "Re: hi\n  To: attacker@x.com ", from: "Me <me@proton.me>\nCC: y@x.com" },
      env,
    );
    expect(out).toMatch(/^ {2}Subject: Re: hi +To: attacker@x\.com *$/m);
    expect(out.split("\n").filter((l) => /^\s*(To|CC):/.test(l))).toEqual(["  To: a@x.com"]);
  });
});
