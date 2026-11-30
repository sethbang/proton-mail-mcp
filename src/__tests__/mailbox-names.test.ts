import { describe, it, expect } from "vitest";
import { resolveMailboxName, suggestMailboxes, toLabelPath, didYouMean } from "../mailbox-names.js";

const listed = [
  { path: "INBOX", specialUse: "\\Inbox" },
  { path: "Sent", specialUse: "\\Sent" },
  { path: "Spam", specialUse: "\\Junk" },
  { path: "All Mail", specialUse: "\\All" },
  { path: "Folders/Work", specialUse: "" },
  { path: "Folders/Clients/Work", specialUse: "" },
  { path: "Folders/Receipts", specialUse: "" },
  { path: "Labels/Important", specialUse: "" },
];

describe("resolveMailboxName", () => {
  it("prefers the exact path", () => {
    expect(resolveMailboxName("Folders/Work", listed).path).toBe("Folders/Work");
  });

  it("resolves case, special-use names and the Folders/ prefix", () => {
    expect(resolveMailboxName("sent", listed).path).toBe("Sent");
    expect(resolveMailboxName("junk", listed).path).toBe("Spam");
    expect(resolveMailboxName("all mail", listed).path).toBe("All Mail");
    expect(resolveMailboxName("receipts", listed).path).toBe("Folders/Receipts");
    expect(resolveMailboxName("Work", listed).path).toBe("Folders/Work");
  });

  it("resolves labels by bare or prefixed name, any case", () => {
    expect(resolveMailboxName("important", listed, "label").path).toBe("Labels/Important");
    expect(resolveMailboxName("labels/IMPORTANT", listed, "label").path).toBe("Labels/Important");
  });

  it("keeps folders and labels apart", () => {
    expect(resolveMailboxName("Important", listed, "folder").path).toBeUndefined();
    expect(resolveMailboxName("Receipts", listed, "label").path).toBeUndefined();
  });

  it("doesn't guess between two mailboxes with the same name", () => {
    const res = resolveMailboxName("work", [{ path: "Folders/A/Work" }, { path: "Folders/B/Work" }]);
    expect(res.path).toBeUndefined();
    expect(res.suggestions).toEqual(["Folders/A/Work", "Folders/B/Work"]);
  });

  it("suggests near misses", () => {
    expect(resolveMailboxName("Recipts", listed).suggestions).toContain("Folders/Receipts");
  });
});

describe("suggestMailboxes / didYouMean", () => {
  it("returns nothing for an unrelated name", () => {
    expect(
      suggestMailboxes(
        "zzzzzzzz",
        listed.map((m) => m.path),
      ),
    ).toEqual([]);
    expect(didYouMean([])).toBe("");
  });
});

describe("toLabelPath", () => {
  it("accepts bare and prefixed names and refuses folders", () => {
    expect(toLabelPath("Work")).toBe("Labels/Work");
    expect(toLabelPath("labels/Work")).toBe("Labels/Work");
    expect(() => toLabelPath("Folders/Work")).toThrow(/is a folder/);
  });
});

describe("namespace containers are never suggested (QA 2026-11-27)", () => {
  it("doesn't offer Folders for a missing Folders/X", () => {
    const res = resolveMailboxName("Folders/DoesNotExist", [
      { path: "Folders", noSelect: true },
      { path: "Folders/Work" },
      { path: "INBOX" },
    ]);
    expect(res.path).toBeUndefined();
    expect(res.suggestions).not.toContain("Folders");
  });
});
