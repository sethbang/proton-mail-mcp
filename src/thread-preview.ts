/** Dry-run previews for the thread tools (move_thread, delete_thread, flag_thread). */
import type { MailboxCopy, ThreadMember, ThreadOpResult } from "./imap-service.js";
import { plural } from "./text.js";
import { rowSubject } from "./message-rows.js";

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
    lines.push(
      `  ${m.folder} UID ${m.uid} | ${m.date} | ${m.subject ? rowSubject(m.subject) : "(no subject)"}${also}${skipped}`,
    );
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

/** Whether any folder in a thread operation failed or refused messages (QA 2026-11-26). */
export function threadResultIsPartial(result: ThreadOpResult): boolean {
  return result.perFolder.some((p) => !!p.error || (p.failed?.length ?? 0) > 0 || (p.notApplied?.length ?? 0) > 0);
}

/**
 * A live thread operation's result, one line per folder acted on. Moves name
 * the messages' new UIDs (in `newUidsIn`, default the destination); a folder
 * left alone says why; a folder whose members were gone at action time says
 * Bridge may be catching up instead of reading "0 affected" (QA 2026-11-30).
 */
export function formatThreadResult(
  result: ThreadOpResult,
  verb: string,
  destination?: string,
  newUidsIn: string | undefined = destination,
): string {
  const partial = threadResultIsPartial(result);
  const lines = [
    `${partial ? "[partial] " : ""}${verb} ${plural(result.total, "message")} across ${plural(result.perFolder.length, "folder")}${destination ? ` (destination: ${destination})` : ""}:`,
  ];
  for (const p of result.perFolder) {
    if (p.skipped && !p.error) {
      lines.push(`  ${p.folder}: skipped (${p.skipped})`);
      continue;
    }
    if (p.gone && !p.error) {
      lines.push(
        `  ${p.folder}: nothing left to act on (Bridge may still be catching up after an earlier step; check with get_thread in a minute)`,
      );
      continue;
    }
    const newUidsStr = p.newUids?.length
      ? `; now ${p.newUids.length === 1 ? "UID" : "UIDs"} ${p.newUids.join(", ")}${(p.newUidsIn ?? newUidsIn) ? ` in ${p.newUidsIn ?? newUidsIn}` : ""}`
      : "";
    const notFoundStr = p.notFound.length > 0 ? `, ${p.notFound.length} not found` : "";
    const failedStr = p.failed?.length ? `, ${p.failed.length} refused (UIDs ${p.failed.slice(0, 20).join(", ")})` : "";
    const notAppliedStr = p.notApplied?.length
      ? `, change didn't stick on ${p.notApplied.length} (UIDs ${p.notApplied.slice(0, 20).join(", ")}; Bridge may still be syncing, so retry in a minute)`
      : "";
    const errStr = p.error ? `, error: ${p.error}` : "";
    lines.push(`  ${p.folder}: ${p.affected} affected${notFoundStr}${failedStr}${notAppliedStr}${errStr}${newUidsStr}`);
  }
  if (result.alsoAffected.length > 0) {
    lines.push(
      `Also shown in, and changing with them: ${formatCopies(result.alsoAffected)} (Bridge can take a minute or two to show it).`,
    );
  }
  if (result.perFolder.some((p) => p.gone && !p.error)) {
    lines.push(
      "Counts can lag while Bridge syncs: Proton applies a change to the message, so a copy changed through another folder may show 0 here.",
    );
  }
  if (partial) lines.push("Some messages were not changed; see the counts above. Nothing else was rolled back.");
  return lines.join("\n");
}
