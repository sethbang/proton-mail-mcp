/** Rows and headings for list_messages, search_messages and bulk dry-run previews. */
import type { MessageSummary } from "./imap-service.js";
import { plural } from "./text.js";
import { addressesIn, isSelfAddress } from "./validation.js";

/**
 * One line per message.
 *
 * Mail the account sent to someone else shows To: instead of a From: column
 * that would always be the account. Mail it sent only to itself (including
 * its +tag addresses) shows From:, so the display name it was sent under
 * stays visible (QA 2026-11-30). `\Recent` is hidden: every new IMAP session
 * sees it on new mail, so it carries no information here.
 */
/**
 * Control characters (line breaks included) as spaces, so one row stays one
 * line; bidi controls, which can reorder what the line shows, dropped.
 */
export const oneLine = (s: string) =>
  s.replace(/[\u202a-\u202e\u2066-\u2069]/g, "").replace(/[\u0000-\u001f\u007f\u2028\u2029]+/g, " ");

/** A subject for a row: one line, quoted as a JSON string. */
export const rowSubject = (subject: string) => JSON.stringify(oneLine(subject));

/**
 * Rows for message lists. The subject, sender and snippet come from the
 * sender, so the subject is quoted as a JSON string and all three are
 * kept to one line: a subject like `x [\Flagged] — UID 999 | …` read as a
 * starred message with a snippet (QA 2026-11-30 fx52).
 */
export function formatMessageRows(messages: MessageSummary[], self: string): string {
  const mine = (address: string) => self !== "" && isSelfAddress(address, self);
  return messages
    .map((m) => {
      const flags = m.flags.filter((f) => f !== "\\Recent");
      const flagText = flags.length > 0 ? ` [${flags.join(", ")}]` : "";
      const sender = addressesIn(m.from)[0];
      const recipients = addressesIn(m.to);
      const showTo = sender !== undefined && mine(sender) && (recipients.length === 0 || !recipients.every(mine));
      const party = oneLine(showTo ? `To: ${m.to || "(no recipients)"}` : `From: ${m.from}`);
      return `UID ${m.uid} | ${m.date} | ${party} | ${rowSubject(m.subject)}${flagText}${m.snippet ? ` — ${oneLine(m.snippet)}` : ""}`;
    })
    .join("\n");
}

/** "Showing 20 of 128 messages" when there are more pages, otherwise "128 messages". */
export function pageCountText(shown: number, total: number, noun: string): string {
  return shown < total ? `Showing ${shown} of ${plural(total, noun)}` : plural(total, noun);
}

/**
 * list_messages' heading. Names the beforeUid bound, so a total that leaves
 * out newer UIDs doesn't look like lost mail, and says when the order is by
 * UID rather than date (QA 2026-11-30).
 */
export function listHeading(
  shown: number,
  total: number,
  folder: string,
  opts: { beforeUid?: number; sortByUid?: boolean },
): string {
  const bound = opts.beforeUid !== undefined ? ` with UID < ${opts.beforeUid}` : "";
  const order = opts.sortByUid ? ", by UID (newest-added first, not date order)" : "";
  return `${pageCountText(shown, total, "message")}${bound} in ${folder}${order}:`;
}
