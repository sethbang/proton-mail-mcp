import { describe, it, expect } from "vitest";
import { formatThreadPreview, threadMoveSkip } from "../thread-preview.js";
import type { ThreadMember } from "../imap-service.js";

const row = (folder: string, uid: number): ThreadMember =>
  ({ folder, uid, date: "2026-11-30", subject: "PQA", from: "a@b", to: "", flags: [] }) as unknown as ThreadMember;

const count = (n: number) => `Would act on ${n}:`;

/** QA 2026-11-30: a trashed thread previewed as 3 expunges from All Mail, then failed live. */
describe("thread dry runs promise only what the live run does", () => {
  it("lists an All Mail row as skipped and leaves it out of the count", () => {
    const text = formatThreadPreview([row("All Mail", 242), row("INBOX", 5)], count, true, threadMoveSkip(undefined));
    expect(text).toContain("Would act on 1:");
    expect(text).toMatch(/All Mail UID 242 .*\[skipped: found only in All Mail/);
    expect(text).not.toMatch(/INBOX UID 5 .*skipped/);
  });

  it("skips a Trash row for a soft delete but counts it for a permanent one", () => {
    const members = [row("Trash", 68), row("Trash", 69)];
    expect(formatThreadPreview(members, count, true, threadMoveSkip("Trash"))).toContain("Would act on 0:");
    expect(formatThreadPreview(members, count, true, threadMoveSkip("Trash"))).toContain("[skipped: already in Trash]");
    const permanent = formatThreadPreview(members, count, true, threadMoveSkip(undefined));
    expect(permanent).toContain("Would act on 2:");
    expect(permanent).not.toContain("skipped");
  });

  it("counts every row when nothing is skipped (flag_thread)", () => {
    expect(formatThreadPreview([row("All Mail", 1), row("INBOX", 2)], count, true)).toContain("Would act on 2:");
  });
});
