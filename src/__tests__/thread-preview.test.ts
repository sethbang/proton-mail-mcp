import { describe, it, expect } from "vitest";
import { formatThreadPreview, formatThreadResult, threadMoveSkip } from "../thread-preview.js";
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

describe("formatThreadResult (QA 2026-11-30)", () => {
  it("formatThreadResult: skipped and gone folders", () => {
    const text = formatThreadResult(
      {
        total: 2,
        alsoAffected: [],
        perFolder: [
          { folder: "INBOX", affected: 2, notFound: [], newUids: [51, 52] },
          { folder: "Archive", affected: 0, notFound: [], skipped: "already in Archive" },
          { folder: "Sent", affected: 0, notFound: [], gone: true },
        ],
      },
      "Moved",
      "Archive",
    );
    expect(text.split("\n")).toEqual([
      "Moved 2 messages across 3 folders (destination: Archive):",
      "  INBOX: 2 affected; now UIDs 51, 52 in Archive",
      "  Archive: skipped (already in Archive)",
      "  Sent: nothing left to act on (Bridge may still be catching up after an earlier step; check with get_thread in a minute)",
      "Counts can lag while Bridge syncs: Proton applies a change to the message, so a copy changed through another folder may show 0 here.",
    ]);
  });

  it("names where new UIDs are when there is no destination", () => {
    const text = formatThreadResult(
      { total: 1, alsoAffected: [], perFolder: [{ folder: "INBOX", affected: 1, notFound: [], newUids: [7] }] },
      "Moved to Trash",
      undefined,
      "Trash",
    );
    expect(text).toContain("  INBOX: 1 affected; now UID 7 in Trash");
    expect(text).not.toContain("Counts can lag");
  });
});

describe("formatThreadResult uses each folder's resolved destination", () => {
  it("prefers the per-folder name over the caller's", () => {
    const text = formatThreadResult(
      {
        total: 1,
        alsoAffected: [],
        perFolder: [{ folder: "INBOX", affected: 1, notFound: [], newUids: [8], newUidsIn: "Folders/Work" }],
      },
      "Moved",
      "Work",
    );
    expect(text).toContain("  INBOX: 1 affected; now UID 8 in Folders/Work");
  });
});
