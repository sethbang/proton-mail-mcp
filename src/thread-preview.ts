/** Dry-run previews for the thread tools (move_thread, delete_thread, flag_thread). */
import type { MailboxCopy, ThreadMember } from "./imap-service.js";

/**
 * Build the dry-run preview line for a thread operation. When `acrossFolders`
 * is false (the default), append a hint pointing at the broader scope —
 * threads typically span INBOX + Sent + All Mail under Proton's label model,
 * and the per-folder default routinely under-counts by 4–5×. The hint runs
 * AFTER the per-folder breakdown so callers see what the current call will
 * touch *before* the suggestion to widen it.
 */
export function acrossFoldersDryRunHint(acrossFolders: boolean, scannedFolders?: string[]): string {
  if (acrossFolders) return "";
  // Name the folders that actually appeared in the breakdown when callers pass
  // them in. Earlier wording ("only the seed message's folder was scanned")
  // was contradictory in cases where the seed resolved through All Mail to a
  // user folder — the listing said `Folders/Archive: N UIDs` while the hint
  // implied only one folder was touched. Now the hint names the same folder
  // set the breakdown lists, so the two never disagree.
  const folderList = scannedFolders && scannedFolders.length > 0 ? ` (${scannedFolders.join(", ")})` : "";
  return `\nNote: scanned only the seed message's resolved folder${folderList}. For threads that may span INBOX + Sent + All Mail, pass acrossFolders:true to widen the scope.`;
}

/** "Sent UID 19, INBOX UID 27". */
export function formatCopies(copies: MailboxCopy[]): string {
  return copies.map((c) => `${c.folder} UID ${c.uid}`).join(", ");
}

/**
 * A thread dry-run: one row per message with the copy that will be acted on,
 * its date and subject, and its other mailbox copies, which change too.
 */
export function formatThreadPreview(
  members: ThreadMember[],
  headline: (count: number) => string,
  acrossFolders: boolean,
  skip: (m: ThreadMember) => string | undefined = () => undefined,
): string {
  // Rows the live run leaves alone are listed with why, and not counted, so
  // the preview never promises what the live run refuses (QA 2026-11-30:
  // a trashed thread previewed as 3 expunges from All Mail, then failed).
  const reasons = members.map(skip);
  const shown = members.slice(0, 50);
  const lines = [`[Dry-run] ${headline(reasons.filter((r) => r === undefined).length)}`];
  shown.forEach((m, i) => {
    const others = (m.copies ?? []).filter((c) => !/^all mail$/i.test(c.folder));
    const also = others.length ? ` (also in ${formatCopies(others)})` : "";
    const skipped = reasons[i] ? ` [skipped: ${reasons[i]}]` : "";
    lines.push(`  ${m.folder} UID ${m.uid} | ${m.date} | ${m.subject || "(no subject)"}${also}${skipped}`);
  });
  if (members.length > shown.length) lines.push(`  …and ${members.length - shown.length} more`);
  if (members.some((m) => (m.copies ?? []).some((c) => !/^all mail$/i.test(c.folder)))) {
    lines.push('Copies listed as "also in" are the same message shown in another mailbox, so they change too.');
  }
  return lines.join("\n") + acrossFoldersDryRunHint(acrossFolders, [...new Set(members.map((m) => m.folder))]);
}

/** Why a move or delete would leave a thread member alone, or undefined when it acts on it. */
export function threadMoveSkip(destination: string | undefined): (m: ThreadMember) => string | undefined {
  return (m) => {
    if (/^all mail$/i.test(m.folder)) return "found only in All Mail, which can't move or delete it";
    if (destination && m.folder.toLowerCase() === destination.toLowerCase()) return `already in ${m.folder}`;
    return undefined;
  };
}
