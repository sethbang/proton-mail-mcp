/** Dry-run previews for the send-family tools (send_email, reply_email, reply_all_email, forward_email, send_draft). */
import { htmlToText } from "./html-text.js";
import { truncateText } from "./text.js";
import { addressesIn, sanitizeFilename } from "./validation.js";
import { oneLine } from "./message-rows.js";

export interface SendDryRunOptions {
  label: string;
  /** The From the message goes out with: `"Name <account>"` with a fromName, else the account. */
  from: string;
  to: string;
  cc?: string;
  bcc?: string;
  replyTo?: string;
  subject: string;
  bodyChars: number;
  isHtml: boolean;
  /**
   * The text the caller wrote (the `body` argument), never the quoted or
   * forwarded original: that part is sender-controlled.
   */
  ownText?: string;
  /** For a saved draft: its size as stored, shown instead of body length and format. */
  messageBytes?: number;
  attachmentCount?: number;
  /** Names and sizes, when known, listed instead of just the count. */
  attachmentList?: { filename: string; bytes: number }[];
  /** Forward only: how many attachments the original has. */
  originalAttachments?: number;
  sanitized?: boolean;
  outbound: { external: string[]; blocked: boolean };
  /** Things the message leaves out or shortens, said up front. */
  notes?: string[];
}

export interface SendDryRunEnv {
  /** RESTRICT_OUTBOUND_TO_SELF. */
  restricted: boolean;
  account: string;
  maxAttachmentBytes: number;
}

/** How much of the caller's own text a dry run shows. */
const PREVIEW_CHARS = 300;

/** The first `max` characters of a body as plain text on one line. */
export function textPreview(body: string, isHtml: boolean, max = PREVIEW_CHARS): string {
  const text = isHtml ? htmlToText(body) : body;
  return truncateText(text.replace(/\s+/g, " ").trim(), max);
}

/**
 * The dry-run preview text shared by the send-family tools. Runs after full
 * validation and recipient/body resolution, so it reflects what a live call
 * would put on the wire, minus the send, the Sent-copy check and (for
 * forward) the attachment download.
 *
 * To/Cc/Bcc are all shown: the preview goes only to the caller, who supplied
 * them (QA 2026-11-25). The `[outbound:*]` token reports the guard outcome:
 * `would-block` (live send refused), `self-only-ok` (restricted, all-self),
 * `external:N` (unrestricted, N external recipients) or `self-only`. From,
 * Reply-To and the start of the caller's text are shown too (QA 2026-11-30).
 */
export function sendDryRunText(opts: SendDryRunOptions, env: SendDryRunEnv): string {
  const { external, blocked } = opts.outbound;
  const bccSet = new Set(addressesIn(opts.bcc));
  const tokens = ["dry-run"];
  if (blocked) tokens.push("outbound:would-block");
  else if (env.restricted) tokens.push("outbound:self-only-ok");
  else if (external.length > 0) tokens.push(`outbound:external:${external.length}`);
  else tokens.push("outbound:self-only");

  const lines = [
    `[${tokens.join(" ")}] DRY RUN — ${opts.label} was NOT sent. Resolved outbound:`,
    // A draft's headers can come from a received message (a reply's
    // subject): one line each, outside any fence (release review 2026-11-30).
    `  From: ${oneLine(opts.from)}`,
    `  To: ${oneLine(opts.to)}`,
  ];
  if (opts.cc) lines.push(`  CC: ${oneLine(opts.cc)}`);
  // The dry-run goes only to the caller, who supplied these addresses, so
  // they're shown; the live send keeps them out of the headers others see.
  if (bccSet.size > 0) lines.push(`  BCC: ${oneLine([...bccSet].join(", "))} (hidden from the other recipients)`);
  lines.push(`  Subject: ${oneLine(opts.subject)}`);
  // Proton rewrote a Reply-To to the account's address in live sends, even a
  // +alias of it (QA 2026-11-30 Pace), so the preview can't promise it.
  if (opts.replyTo)
    lines.push(
      `  Reply-To: ${oneLine(opts.replyTo)} (may be rewritten to your From address on send; the result says [reply-to:rewritten] if so)`,
    );
  lines.push(
    opts.messageBytes !== undefined
      ? `  Message: ${opts.messageBytes} bytes as saved in Drafts (headers, body and attachments)`
      : `  Body: ${opts.bodyChars} char(s)${opts.isHtml ? ", HTML" : ", plain text"}${opts.sanitized ? " (sanitized)" : ""}`,
  );
  const own = opts.ownText ? textPreview(opts.ownText, opts.isHtml) : "";
  if (own) lines.push(`  Your text (first ${PREVIEW_CHARS} chars): ${own}`);
  if (opts.attachmentList?.length) {
    const total = opts.attachmentList.reduce((n, a) => n + a.bytes, 0);
    lines.push(
      `  Attachments: ${opts.attachmentList.map((a) => `${sanitizeFilename(a.filename)} (${a.bytes} bytes)`).join(", ")}; ${total} bytes of ${env.maxAttachmentBytes} allowed`,
    );
  } else if (opts.attachmentCount && opts.attachmentCount > 0) {
    lines.push(`  Attachments: ${opts.attachmentCount}`);
  } else if (opts.originalAttachments) {
    lines.push(
      `  Attachments: none (the original has ${opts.originalAttachments}; name them in attachmentParts to include them)`,
    );
  } else {
    lines.push("  Attachments: none");
  }
  if (external.length > 0) {
    lines.push(`  External (non-self) recipients: ${external.join(", ")}`);
    lines.push(
      blocked
        ? `  ⚠ A live send is REFUSED — RESTRICT_OUTBOUND_TO_SELF is set and these are outside ${env.account}.`
        : `  ⚠ A live call WILL send real mail to the above external address(es). Verify before sending.`,
    );
  } else {
    lines.push(`  All recipients are the authenticated account itself — a live send loops back to you.`);
  }
  for (const note of opts.notes ?? []) lines.push(`  Note: ${note}`);
  lines.push(
    "  Not checked: whether the SMTP server is reachable and accepts the login. Run check_connection for that.",
  );
  return lines.join("\n");
}

/**
 * The tokens that lead a successful send's result. `sent-copy:*` stays
 * first; `smtp:accepted` says separately that the message went out, which
 * every non-error send result means (QA 2026-11-30).
 */
export function sendResultTokens(sent: "verified" | "pending" | "unverified", extra: string[]): string[] {
  return [`sent-copy:${sent}`, "smtp:accepted", ...extra];
}

/**
 * "to A with CC to B and BCC to 2 recipients": who a sent message went to,
 * BCC as a count only (QA 2026-11-30: send_draft listed all three as one
 * flat list, so CC and BCC read as To).
 */
export function recipientsText(to: string, cc: string | undefined, bcc: string | undefined): string {
  const bccCount = new Set(addressesIn(bcc)).size;
  return `to ${to}${cc ? ` with CC to ${cc}` : ""}${bccCount ? ` and BCC to ${bccCount} recipient${bccCount === 1 ? "" : "s"}` : ""}`;
}
