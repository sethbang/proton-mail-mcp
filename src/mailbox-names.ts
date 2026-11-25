/**
 * Turning what a caller typed into a real mailbox path.
 *
 * Proton Bridge names are exact: "Work" is not "Folders/Work", "sent" is not
 * "Sent" (only INBOX is case-insensitive, by IMAP rule), and a label is
 * "Labels/X" in one tool and "X" in another. The QA audit (2026-11-25, pain
 * point 7) found agents tripping on all of these with no hint of the right
 * name. These pure functions resolve an unambiguous intent and otherwise
 * suggest the closest real names; ImapService applies them only after an
 * exact name has failed, so a correct name costs nothing extra.
 */

export interface MailboxEntry {
  path: string;
  specialUse?: string;
  /** A namespace container (\Noselect), which can't hold messages. */
  noSelect?: boolean;
}

/** Names of system mailboxes, which can't be renamed, deleted or nested under. */
export const SYSTEM_MAILBOX_NAME = /^(inbox|sent|drafts|trash|spam|junk|archive|all mail|starred)$/i;

/** Plain-language names for special-use mailboxes. */
const SPECIAL_ALIASES: Record<string, string> = {
  inbox: "\\Inbox",
  sent: "\\Sent",
  "sent mail": "\\Sent",
  "sent items": "\\Sent",
  draft: "\\Drafts",
  drafts: "\\Drafts",
  trash: "\\Trash",
  bin: "\\Trash",
  deleted: "\\Trash",
  "deleted items": "\\Trash",
  spam: "\\Junk",
  junk: "\\Junk",
  archive: "\\Archive",
  "all mail": "\\All",
  all: "\\All",
  starred: "\\Flagged",
  flagged: "\\Flagged",
};

export type MailboxKind = "folder" | "label" | "any";

/** A resolved path, or (when nothing matched unambiguously) the closest names. */
export interface Resolution {
  path?: string;
  suggestions: string[];
}

const lower = (s: string) => s.toLowerCase();
const leaf = (p: string) => p.split("/").pop() ?? p;

/**
 * Resolve `input` against the listed mailboxes.
 *
 * In order: the exact path; the same path in another case; for folders, a
 * special-use name ("sent", "spam", "all mail"); `Folders/<input>` or
 * `Labels/<input>`; a unique mailbox whose last segment is `input`. A name
 * that matches more than one mailbox is not guessed at: it comes back as
 * suggestions.
 */
export function resolveMailboxName(input: string, mailboxes: MailboxEntry[], kind: MailboxKind = "any"): Resolution {
  const wanted = input.trim();
  // Containers like "Folders" can't hold messages, so they are never an
  // answer or a suggestion ("Did you mean: 'Folders'?", QA 2026-11-27).
  const usable = mailboxes.filter((m) => !m.noSelect && !/^(folders|labels)$/i.test(m.path));
  const pool = usable.filter((m) =>
    kind === "label" ? /^labels\//i.test(m.path) : kind === "folder" ? !/^labels\//i.test(m.path) : true,
  );
  const exact = pool.find((m) => m.path === wanted);
  if (exact) return { path: exact.path, suggestions: [] };

  const bare = kind === "label" ? wanted.replace(/^labels\//i, "") : wanted;
  const candidates: string[][] = [pool.filter((m) => lower(m.path) === lower(wanted)).map((m) => m.path)];
  if (kind !== "label") {
    const use = SPECIAL_ALIASES[lower(wanted)];
    if (use) candidates.push(pool.filter((m) => lower(m.specialUse ?? "") === lower(use)).map((m) => m.path));
    candidates.push(pool.filter((m) => lower(m.path) === lower(`Folders/${wanted}`)).map((m) => m.path));
  }
  if (kind !== "folder") {
    candidates.push(pool.filter((m) => lower(m.path) === lower(`Labels/${bare}`)).map((m) => m.path));
  }
  candidates.push(pool.filter((m) => lower(leaf(m.path)) === lower(leaf(bare))).map((m) => m.path));

  for (const found of candidates) {
    const unique = [...new Set(found)];
    if (unique.length === 1) return { path: unique[0], suggestions: [] };
    if (unique.length > 1) return { suggestions: unique.slice(0, 5) };
  }
  return {
    suggestions: suggestMailboxes(
      bare,
      pool.map((m) => m.path),
    ),
  };
}

/** Up to three listed paths closest to `input` by edit distance or containment. */
export function suggestMailboxes(input: string, paths: string[]): string[] {
  const needle = lower(input);
  const scored = paths
    .map((p) => {
      const full = lower(p);
      const last = lower(leaf(p));
      const contains = needle.length >= 3 && (full.includes(needle) || needle.includes(last));
      const distance = Math.min(editDistance(needle, full), editDistance(needle, last));
      return { p, score: contains ? 0 : distance };
    })
    .filter((s) => s.score <= Math.max(2, Math.floor(needle.length / 3)))
    .sort((a, b) => a.score - b.score || a.p.localeCompare(b.p));
  return scored.slice(0, 3).map((s) => s.p);
}

/** " Did you mean: A, B?" or "". */
export function didYouMean(suggestions: string[]): string {
  return suggestions.length ? ` Did you mean: ${suggestions.map((s) => `"${s}"`).join(", ")}?` : "";
}

function editDistance(a: string, b: string): number {
  if (a === b) return 0;
  const prev = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    let diag = prev[0];
    prev[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const up = prev[j];
      prev[j] = Math.min(prev[j] + 1, prev[j - 1] + 1, diag + (a[i - 1] === b[j - 1] ? 0 : 1));
      diag = up;
    }
  }
  return prev[b.length];
}

/**
 * A label as `Labels/<name>`, from either "Work" or "Labels/Work" (any case of
 * the prefix). create_label takes bare names and the label tools took only
 * prefixed ones; both forms now work everywhere.
 */
export function toLabelPath(input: string): string {
  const name = input.trim();
  if (/^labels\//i.test(name)) return `Labels/${name.slice("labels/".length)}`;
  if (/^folders\//i.test(name)) {
    throw new Error(`"${name}" is a folder, not a label. Labels are named "Labels/<name>" (or just "<name>").`);
  }
  return `Labels/${name}`;
}
