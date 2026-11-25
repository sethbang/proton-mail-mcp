/**
 * Preparing a saved draft's raw RFC 5322 source for sending (send_draft).
 *
 * A draft keeps its Bcc header so the recipients survive in Drafts; that
 * header must never reach the people the mail is sent to, and neither may
 * Bridge's internal X-Pm-* headers, which every draft carries. The draft's
 * Message-ID and Date are replaced too: the Message-ID still names the copy in
 * Drafts, and the Date is when the draft was written, not when it was sent.
 */
import { randomUUID } from "node:crypto";

const HEADER_NAME = /^([!-9;-~]+):/;

/** Split raw source into its header lines (folded lines joined to the header they continue) and body. */
function splitHeaders(raw: Buffer): { lines: string[]; body: Buffer; eol: string } {
  const text = raw.toString("latin1");
  const crlf = text.indexOf("\r\n\r\n");
  const lf = text.indexOf("\n\n");
  const useCrlf = crlf !== -1 && (lf === -1 || crlf <= lf);
  const end = useCrlf ? crlf : lf;
  if (end === -1) throw new Error("The draft has no header/body separator, so it can't be sent as is.");
  const eol = useCrlf ? "\r\n" : "\n";
  const lines: string[] = [];
  for (const line of text.slice(0, end).split(eol)) {
    if (/^[ \t]/.test(line) && lines.length) lines[lines.length - 1] += eol + line;
    else lines.push(line);
  }
  return { lines, body: raw.subarray(end + eol.length * 2), eol };
}

/**
 * The draft's source with Bcc removed and a fresh Message-ID and Date.
 * Returns the new source and its Message-ID (for verifying the Sent copy).
 */
export function prepareDraftForSending(
  raw: Buffer,
  fromAddress: string,
  now: Date = new Date(),
  threading?: { inReplyTo: string; references: string[] },
): { source: Buffer; messageId: string } {
  const { lines, body, eol } = splitHeaders(raw);
  const domain = fromAddress.split("@")[1] || "localhost";
  const messageId = `<${randomUUID()}@${domain}>`;
  // Bridge leaves a draft's own internal ID as a References entry
  // ("<id@protonmail.internalid>"); it means nothing to recipients and is
  // Bridge-internal, so it never goes out (QA 2026-11-27).
  const cleaned = lines
    .map((line) => {
      if (!/^references:/i.test(line)) return line;
      const refs = (line.slice(line.indexOf(":") + 1).match(/<[^>]+>/g) ?? []).filter(
        (r) => !/@protonmail\.internalid>$/i.test(r),
      );
      return refs.length ? `References: ${refs.join(" ")}` : "";
    })
    .filter(Boolean);
  const kept = cleaned.filter((line) => {
    const name = HEADER_NAME.exec(line)?.[1]?.toLowerCase() ?? "";
    // X-Pm-*: Bridge's internal headers (Internal-Id, Gluon-Id, ...), which
    // drafts carry (live probe, 2026-11-26) and recipients must not get.
    if (threading && (name === "in-reply-to" || name === "references")) return false;
    return name !== "bcc" && name !== "message-id" && name !== "date" && !name.startsWith("x-pm-");
  });
  kept.push(`Message-ID: ${messageId}`, `Date: ${now.toUTCString().replace("GMT", "+0000")}`);
  // Threading for a reply, rebuilt from the original: Bridge keeps none on a
  // saved draft (live probe, 2026-11-27).
  if (threading) {
    kept.push(`In-Reply-To: ${threading.inReplyTo}`);
    if (threading.references.length) kept.push(`References: ${threading.references.join(" ")}`);
  }
  const head = Buffer.from(kept.join(eol) + eol + eol, "latin1");
  return { source: Buffer.concat([head, body]), messageId };
}
