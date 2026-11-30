import { describe, it, expect } from "vitest";
import { formatMessageActionPreview, messageActionRefused, newUidsSentence } from "../message-preview.js";
import type { MessageActionPlan } from "../imap-service.js";

const SELF = "me@pm.me";
const row = { uid: 40, subject: "Hello", from: "a@x.com", to: SELF, date: "2026-11-29T00:00:00.000Z", flags: [] };
const plan = (p: Partial<MessageActionPlan>): MessageActionPlan => ({
  uid: 40,
  row,
  from: "INBOX",
  target: "Archive",
  ...p,
});
const first = (s: string) => s.split("\n")[0];

describe("formatMessageActionPreview", () => {
  it("move", () => {
    const out = formatMessageActionPreview(plan({}), "move", "INBOX", SELF, ["Note: x"]);
    expect(first(out)).toBe("[Dry-run] Would move UID 40 from INBOX to Archive:");
    expect(out).toContain("Hello");
    expect(out).toContain("Note: x");
  });

  it("soft delete", () => {
    const out = formatMessageActionPreview(plan({ target: "Trash" }), "trash", "INBOX", SELF);
    expect(first(out)).toBe("[Dry-run] Would move UID 40 from INBOX to Trash:");
  });

  it("soft delete already in Trash", () => {
    const out = formatMessageActionPreview(
      plan({ from: "Trash", target: "Trash", already: true }),
      "trash",
      "Trash",
      SELF,
    );
    expect(first(out)).toBe(
      "[Dry-run] Nothing to do: UID 40 is already in Trash. To remove it for good, use permanent: true with confirm: true; that can't be undone.",
    );
  });

  it("permanent via Trash and from Trash", () => {
    expect(
      first(formatMessageActionPreview(plan({ target: "Trash", viaTrash: true }), "permanent", "INBOX", SELF)),
    ).toBe(
      "[Dry-run] Would permanently delete UID 40 from INBOX (moved to Trash, then removed there; can't be undone):",
    );
    expect(
      first(formatMessageActionPreview(plan({ from: "Trash", target: "Trash" }), "permanent", "Trash", SELF)),
    ).toBe("[Dry-run] Would permanently delete UID 40 from Trash (can't be undone):");
  });

  it("from All Mail: real copy, already there, folderless", () => {
    const real = plan({ from: "Archive", target: "Trash", viewCopy: { folder: "Archive", uid: 9 } });
    expect(first(formatMessageActionPreview(real, "trash", "All Mail", SELF))).toBe(
      "[Dry-run] Would move UID 40 in All Mail from its real folder Archive (UID 9) to Trash:",
    );
    const already = plan({ from: "Archive", already: true, viewCopy: { folder: "Archive", uid: 9 } });
    expect(first(formatMessageActionPreview(already, "move", "All Mail", SELF))).toBe(
      "[Dry-run] Nothing to do: UID 40 in All Mail is already in Archive (UID 9).",
    );
    const none = plan({ from: "All Mail", folderless: true });
    expect(first(formatMessageActionPreview(none, "move", "All Mail", SELF))).toBe(
      "[Dry-run] UID 40 in All Mail is in no folder; it would be filed into Archive:",
    );
  });
});

describe("messageActionRefused", () => {
  it("a soft delete already in Trash is an error, as the live run is", () => {
    expect(messageActionRefused(plan({ from: "Trash", target: "Trash", already: true }))).toBe(true);
  });
  it("an All Mail UID already in place is not an error (the live run reports it as done)", () => {
    expect(messageActionRefused(plan({ already: true, viewCopy: { folder: "Archive", uid: 9 } }))).toBe(false);
    expect(messageActionRefused(plan({}))).toBe(false);
  });
  it("formats without a row", () => {
    const out = formatMessageActionPreview(
      { from: "Trash", target: "Trash", already: true, uid: 999 },
      "trash",
      "Trash",
      SELF,
    );
    expect(out).toBe(
      "[Dry-run] Nothing to do: UID 999 is already in Trash. To remove it for good, use permanent: true with confirm: true; that can't be undone.",
    );
  });
});

describe("newUidsSentence (bulk_move, bulk_delete)", () => {
  it("lists up to 50 UIDs in the destination", () => {
    expect(newUidsSentence("Trash", [2, 3])).toBe(" New UIDs in Trash: 2, 3.");
    expect(newUidsSentence("Trash", [])).toBe("");
    expect(
      newUidsSentence(
        "Archive",
        Array.from({ length: 51 }, (_, i) => i + 1),
      ),
    ).toMatch(/: 1, 2, .*, 50, …\.$/);
  });
});
