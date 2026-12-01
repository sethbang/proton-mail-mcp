import { createHash } from "node:crypto";
import { ImapFlow } from "imapflow";
import type { ConnectionOptions } from "node:tls";
import type { FetchMessageObject, MessageAddressObject, MessageStructureObject, SearchObject } from "imapflow";
import { htmlToText } from "./html-text.js";
import {
  validateFolderPath,
  validatePartNumber,
  assertSinceBeforeNotIdentical,
  assertSizeRange,
  tagMailError,
  assertMoveDestination,
  assertFolderDestination,
  assertNoFlagOverlap,
  isSelfAddress,
  sanitizeFilename,
} from "./validation.js";
import { SpecialFolderResolver, type SpecialFolders } from "./special-folders.js";
import {
  resolveMailboxName,
  didYouMean,
  toLabelPath,
  SYSTEM_MAILBOX_NAME,
  type MailboxEntry,
  type MailboxKind,
} from "./mailbox-names.js";
import { cutText, truncateText } from "./text.js";

export type { SpecialFolders } from "./special-folders.js";

export interface ImapConfig {
  host: string;
  port: number;
  secure: boolean;
  auth: {
    user: string;
    pass: string;
  };
  debug?: boolean;
  connectionTimeout?: number;
  /** Max wait for the server greeting once TCP is up (imapflow default: 16s). */
  greetingTimeout?: number;
  /**
   * Max idle time on an established socket before the operation fails.
   * imapflow's default is 300s, which is how a stalled server turned into a
   * tool call that appeared to hang forever. Set explicitly by index.ts.
   */
  socketTimeout?: number;
  /** Passed to imapflow for both implicit TLS and the STARTTLS upgrade. */
  tls?: ConnectionOptions;
  maxAttachmentSize?: number;
}

export interface MessageSummary {
  uid: number;
  subject: string;
  from: string;
  to: string;
  date: string;
  flags: string[];
  snippet?: string;
  /**
   * Message-ID header value. Populated by every fetch path that requests envelopes.
   * Empty string when the envelope had no Message-ID (rare in practice). Used by
   * threadOp to re-resolve per-folder UIDs at mutation time, sidestepping the
   * stale-snapshot problem on Proton's label-cascade model.
   */
  messageId?: string;
  /**
   * Bridge's X-Pm-Internal-Id: the identity of the Proton message, shared by
   * its mailbox copies and not by other messages with the same Message-ID.
   * Fetched where copies are merged (threads); undefined elsewhere.
   */
  internalId?: string;
}

/** One page of a message listing. */
export interface MessagePage {
  messages: MessageSummary[];
  /** Messages matching the listing or search in total, across all pages. */
  total: number;
  /** Date mode: pass as `cursor` to get the next page. Absent on the last page. */
  nextCursor?: string;
  /** sortByUid mode: pass as `beforeUid` to get the next page. Absent on the last page. */
  nextBeforeUid?: number;
}

interface PageCursor {
  key: number;
  uid: number;
}

/**
 * A UID set for an IMAP command, with consecutive UIDs collapsed into
 * ranges: [1,2,3,7,8] becomes "1:3,7:8". A folder-sized set sent as a plain
 * comma list runs to hundreds of kilobytes (All Mail can hold 50k+ messages)
 * and IMAP servers cap command length; as ranges it is usually a few dozen
 * bytes, since SEARCH results are mostly contiguous.
 */
export function uidSet(uids: number[]): string {
  const sorted = [...new Set(uids)].sort((a, b) => a - b);
  const parts: string[] = [];
  for (let i = 0; i < sorted.length;) {
    let j = i;
    while (j + 1 < sorted.length && sorted[j + 1] === sorted[j] + 1) j++;
    parts.push(j > i ? `${sorted[i]}:${sorted[j]}` : String(sorted[i]));
    i = j + 1;
  }
  return parts.join(",");
}

/** X-Pm-Internal-Id from fetched header lines, with folded continuation lines joined. */
function parseInternalId(headers: Buffer | undefined): string | undefined {
  const text = (headers?.toString("utf-8") ?? "").replace(/\r?\n[ \t]+/g, " ");
  return /^x-pm-internal-id:\s*(.+)$/im.exec(text)?.[1]?.trim() || undefined;
}

/** Short fingerprint of what a cursor pages through (folder, and search criteria). */
function cursorScope(scope: string): string {
  return createHash("sha256").update(scope).digest("hex").slice(0, 8);
}

/**
 * Opaque to callers: "<date key ms>-<uid>-<scope>" of the last row on the
 * previous page. The scope ties it to one folder (and one search), so a
 * cursor from another listing is refused instead of paging the wrong
 * folder from an unrelated position (QA 2026-11-26).
 */
function encodeCursor(row: { key: number; uid: number }, scope: string): string {
  return `${row.key}-${row.uid}-${cursorScope(scope)}`;
}

function decodeCursor(cursor: string, scope: string): PageCursor {
  const m = /^(-?\d+)-(\d+)-([0-9a-f]{8})$/.exec(cursor.trim());
  if (!m) {
    throw new Error(`Invalid cursor "${cursor}". Pass the cursor value the previous page ended with, unchanged.`);
  }
  if (m[3] !== cursorScope(scope)) {
    throw new Error(
      "That cursor belongs to a different folder or search. Use it with the same folder and criteria it came from, or leave it out to start from the first page.",
    );
  }
  return { key: Number(m[1]), uid: Number(m[2]) };
}

export interface AttachmentMeta {
  partNumber: string;
  filename: string;
  contentType: string;
  /**
   * Estimated decoded (real file) size in bytes — roughly what a user sees when
   * they save the attachment. IMAP reports the *encoded* octet count; for base64
   * parts that's ~37% larger than the file, so we convert (see
   * `decodedSizeEstimate`). **Approximate (±~2 bytes)** — the true decoded size
   * isn't recoverable from the encoded count without downloading the part, so do
   * NOT treat this as byte-exact (don't pre-allocate buffers or assert on it).
   * Displayed with a leading `~`. The exact saved byte count is returned by
   * `download_attachment` (it reports `bytes.length` of the decoded payload).
   */
  size: number;
  /**
   * Raw IMAP-reported octet count = the size of the part as it travels on the
   * wire (base64-encoded for binary attachments). This is what an inline
   * base64 response actually costs, so the inline-size cap compares against it.
   */
  encodedSize: number;
  /**
   * True for parts not marked `Content-Disposition: attachment` — typically
   * images embedded in an HTML body (logos, banners, tracking pixels). They
   * can still be downloaded, but don't count for `hasAttachment`.
   */
  inline: boolean;
}

export interface MessageDetail {
  uid: number;
  subject: string;
  from: string;
  to: string;
  cc: string;
  /** Set on drafts and on mail the account sent; empty on received mail. */
  bcc: string;
  date: string;
  messageId: string;
  flags: string[];
  body: string;
  bodyFormat: "text" | "html-stripped" | "html";
  truncated: boolean;
  originalLength?: number;
  attachments: AttachmentMeta[];
  /** Additional headers parsed from the raw message, only when `showHeaders: true` was passed. */
  extraHeaders?: Record<string, string>;
}

/** Default folder set walked by get_thread when searching across a mailbox. */
export const DEFAULT_THREAD_FOLDERS = ["INBOX", "Sent", "All Mail"];

/** Extra headers requested/parsed when readMessage is called with `showHeaders: true`. */
const EXTRA_HEADER_NAMES = ["in-reply-to", "references", "reply-to", "list-unsubscribe", "list-id"];

export interface MoveResult {
  success: boolean;
  newUid?: number;
  destination: string;
}

export interface BulkMoveResult {
  moved: number;
  notFound: number[];
  /** UIDs that exist but the server refused to move. */
  failed?: number[];
  newUids: number[];
  destination: string;
}

export interface BulkDeleteResult {
  deleted: number;
  notFound: number[];
  /** UIDs that exist but the server refused to move or delete. */
  failed?: number[];
  newUids?: number[]; // only when permanent=false (move to Trash supports UIDPLUS)
  destination?: string; // resolved Trash path when permanent=false
}

export interface PermanentDeleteResult {
  /** Messages verified gone from Trash. */
  deleted: number;
  notFound: number[];
  /** UIDs (in the source folder) that couldn't be deleted. */
  failed: number[];
  trash: string;
}

export interface BulkFlagResult {
  affected: number;
  /** UIDs where at least one requested change didn't stick (checked after the STORE). */
  notAppliedUids?: number[];
  /** The UIDs changed. */
  uids?: number[];
  notFound: number[];
  /** Flags whose STORE the server silently dropped on every affected UID. */
  notApplied: string[];
}

export interface BulkLabelResult {
  affected: number;
  /** The UIDs changed. */
  uids?: number[];
  notFound: number[];
  /**
   * Labels whose add or remove had no effect on any of the affected UIDs:
   * - add: every COPY was a no-op (label already applied to every UID)
   * - remove: no label-mailbox entries matched any of the affected UIDs
   */
  notApplied: string[];
}

export interface SearchCriteria {
  from?: string;
  to?: string;
  subject?: string;
  body?: string;
  since?: string;
  before?: string;
  seen?: boolean;
  flagged?: boolean;
  larger?: number;
  smaller?: number;
  listId?: string;
  hasAttachment?: boolean;
  /** Case-insensitive substring filter on attachment filenames (e.g. "invoice", ".pdf"). */
  attachmentName?: string;
  /** Case-insensitive MIME-type prefix filter on attachments (e.g. "application/pdf", "image/"). */
  attachmentType?: string;
}

export interface FolderInfo {
  path: string;
  name: string;
  specialUse: string;
  messages: number;
  unseen: number;
  /**
   * True when the IMAP server flagged the mailbox as `\Noselect` — typically a
   * namespace container (e.g. Proton's top-level "Folders" / "Labels") that
   * holds nested mailboxes but cannot itself be opened, written to, or used as
   * a move destination. These entries appear alongside real folders with 0
   * messages and are easily mistaken for empty mailboxes one could plant
   * messages into.
   */
  noSelect?: boolean;
}

export interface FolderStats {
  folder: string;
  total: number;
  unread: number;
  scanned: number;
  truncated: boolean;
  scanLimit: number;
  oldest?: string;
  newest?: string;
  totalBytes?: number;
}

export interface TopSenderRow {
  from: string;
  count: number;
  lastDate?: string;
  /**
   * Set when the caller passes `userAddress` to `topSenders`. "self" when the
   * bucket's address matches the authenticated user (typically rows that come
   * from a folder spanning Sent, like All Mail); "received" otherwise.
   */
  direction?: "self" | "received";
}

export interface TopSendersResult {
  rows: TopSenderRow[];
  scanned: number;
  truncated: boolean;
  scanLimit: number;
  /** Scanned messages left out because they were from the account itself (excludeSelf). */
  excludedSelf: number;
}

/** What a move_message / delete_message dry run found (previewMessageAction). */
export interface MessageActionPlan {
  uid: number;
  /** The message as listed in `folder`; absent when the action is refused before it is looked up. */
  row?: MessageSummary;
  /** The folder the action starts from: `folder`, or the real folder behind an All Mail / Starred UID. */
  from: string;
  /** Destination for a move; Trash for a delete (a permanent delete passes through Trash). */
  target: string;
  /** Nothing to do: a soft delete of a message in Trash, or a view UID whose real copy is already in the target. */
  already?: boolean;
  /** A permanent delete that first moves the message to Trash. */
  viaTrash?: boolean;
  /** The same message's copy in INBOX/Sent, which changes with it. */
  counterpart?: MailboxCopy;
  /** All Mail / Starred: the real copy the action uses. */
  viewCopy?: MailboxCopy;
  /** All Mail / Starred: the message is in no folder and would be filed into the target. */
  folderless?: boolean;
}

export interface PerFolderResult {
  folder: string;
  affected: number;
  notFound: number[];
  /** UIDs that exist but the server refused to act on. */
  failed?: number[];
  /** UIDs where a flag change didn't stick. */
  notApplied?: number[];
  /** The moved messages' UIDs in the destination (move_thread, soft delete_thread). */
  newUids?: number[];
  /** Where newUids are, as the server names it (a destination like "Work" may resolve to "Folders/Work"). */
  newUidsIn?: string;
  /** None of this folder's members were there at action time (Bridge may be catching up). */
  gone?: true;
  /** Why this folder was left alone, e.g. "already in Archive". */
  skipped?: string;
  error?: string;
}

/** One mailbox copy of a message: Proton shows a message once per folder or label it carries. */
export interface MailboxCopy {
  folder: string;
  uid: number;
}

/** A thread member with every mailbox copy of it, not just the one acted on. */
export type ThreadMember = MessageSummary & {
  folder: string;
  /** Total mailbox copies found, this row included. */
  mailboxCopies?: number;
  /** The other copies, one per folder and UID. */
  copies?: MailboxCopy[];
  /** Folders of `copies`, without duplicates. */
  otherFolders?: string[];
};

export interface DeleteFolderResult {
  /** The path deleted (a bare name resolves to it). */
  path: string;
  /** Nested mailboxes deleted along with the folder. */
  children: string[];
  /** Messages in the folder and in each child, where STATUS answered. */
  counts: Array<{ path: string; messages: number }>;
  /** Sum of `counts`; undefined when no count was available. */
  messageCount?: number;
  isLabel: boolean;
  /** Messages moved to `moveContentsTo` before the delete. */
  moved: number;
  dryRun: boolean;
}

export interface ThreadOpResult {
  perFolder: PerFolderResult[];
  total: number;
  /**
   * Copies in real folders other than the ones acted on. Proton stores each
   * message once, so acting on one copy affects these too (e.g. the Sent copy
   * of a message you sent yourself). All Mail is left out: it holds everything.
   */
  alsoAffected: MailboxCopy[];
}

/**
 * All Mail and Starred: views over every folder. Bridge refuses moves and
 * expunges out of them, so mutations must start from a message's real folder.
 */
export function isAggregateView(path: string): boolean {
  return /^(all mail|starred)$/i.test(path.trim());
}

/** Mailboxes that only show messages stored elsewhere: never a message's real folder. */
/** A YYYY-MM-DD date moved by `days`. */
function shiftDate(date: string, days: number): string {
  const d = new Date(`${date}T00:00:00Z`);
  d.setUTCDate(d.getUTCDate() + days);
  return d.toISOString().slice(0, 10);
}

/**
 * since/before as UTC calendar dates, the zone every listing prints: since
 * D keeps INTERNALDATE >= D 00:00Z, before D keeps < D 00:00Z. Bridge's own
 * SEARCH puts SINCE in local time and BEFORE in UTC, so an evening message
 * west of UTC matched neither side of a boundary (QA 2026-11-30).
 */
export function utcDateFilter(
  since: string | undefined,
  before: string | undefined,
): ((d: Date | string | undefined) => boolean) | undefined {
  if (!since && !before) return undefined;
  const lo = since ? Date.parse(`${since}T00:00:00Z`) : -Infinity;
  const hi = before ? Date.parse(`${before}T00:00:00Z`) : Infinity;
  return (d) => {
    const t = d === undefined ? NaN : new Date(d).getTime();
    return Number.isNaN(t) || (t >= lo && t < hi); // no date: keep, as the server matched it
  };
}

function isViewMailbox(mb: { path: string; specialUse?: string }): boolean {
  const use = (mb.specialUse ?? "").toLowerCase();
  return (
    use === "\\all" ||
    use === "\\flagged" ||
    use === "\\trash" ||
    /^(all mail|starred|trash)$/i.test(mb.path) ||
    /^labels\//i.test(mb.path)
  );
}

/**
 * A message date as a Date, or undefined. imapflow returns the raw header
 * text when it can't parse a date, so `envelope.date` can be a string; calling
 * Date methods on it threw (imapflow 2's types surfaced this).
 */
function toDate(value: Date | string | undefined): Date | undefined {
  if (value === undefined) return undefined;
  const d = value instanceof Date ? value : new Date(value);
  return Number.isNaN(d.getTime()) ? undefined : d;
}

/** A message date as ISO 8601, or "" when it is missing or unparseable. */
function isoDate(value: Date | string | undefined): string {
  return toDate(value)?.toISOString() ?? "";
}

function formatAddress(addr?: MessageAddressObject[]): string {
  if (!addr || addr.length === 0) return "";
  // Bridge often repeats the address as the display name; print it once.
  return addr
    .map((a) =>
      a.name && a.name.toLowerCase() !== (a.address ?? "").toLowerCase() ? `${a.name} <${a.address}>` : a.address || "",
    )
    .join(", ");
}

/** Default maximum body length in characters returned by readMessage. */
const DEFAULT_MAX_BODY_LENGTH = 50_000;

/**
 * Find the MIME part number for a given content type in a bodyStructure tree.
 * Returns the first match (depth-first). Parts marked `Content-Disposition: attachment`
 * are skipped — selecting a text/plain attachment as the body would silently return
 * the attachment's content to the caller instead of the real body.
 *
 * Single-part messages have no `part` field on the root node — IMAP
 * implicitly treats those as part "1".
 */
function findPartNumber(structure: MessageStructureObject, targetType: string): string | undefined {
  if (structure.disposition === "attachment") return undefined;
  if (structure.type === targetType) return structure.part || "1";
  if (structure.childNodes) {
    for (const child of structure.childNodes) {
      const found = findPartNumber(child, targetType);
      if (found) return found;
    }
  }
  return undefined;
}

/**
 * Convert HTML to readable plain text using html-to-text.
 * Preserves links as `text [url]`, skips images/tracking pixels,
 * and handles whitespace, entities, and list formatting.
 *
 * `stripUrls: true` drops anchor hrefs entirely — only the visible link text
 * remains. Useful for summarizing newsletters without burning tokens on
 * tracking URLs.
 */
function stripHtml(html: string, stripUrls = false): string {
  return htmlToText(html, { stripUrls });
}

/**
 * Parse RFC 5322 header fields from a raw headers buffer.
 * Handles folded continuation lines (leading WSP on subsequent lines).
 * Returns a lowercase-keyed map of header name → value.
 */
function parseHeaders(raw: string, wanted: readonly string[]): Record<string, string> {
  const wantedSet = new Set(wanted.map((n) => n.toLowerCase()));
  // Unfold: join continuation lines (a line starting with space/tab belongs to the previous header).
  const unfolded = raw.replace(/\r?\n[ \t]+/g, " ");
  const out: Record<string, string> = {};
  for (const line of unfolded.split(/\r?\n/)) {
    const match = line.match(/^([^\s:]+):\s*(.*)$/);
    if (!match) continue;
    const name = match[1].toLowerCase();
    if (!wantedSet.has(name)) continue;
    out[name] = match[2].trim();
  }
  return out;
}

/**
 * Recognize imapflow / IMAP server responses that indicate the target mailbox doesn't exist.
 *
 * imapflow sets canonical signals on the error we should trust first:
 *  - `err.mailboxMissing = true` — set by getMailboxLock when SELECT fails NO and a LIST probe
 *    confirms the mailbox doesn't exist (imap-flow.js ~3580).
 *  - `err.serverResponseCode` — e.g. "NONEXISTENT", "TRYCREATE" from the NO response code.
 *
 * The text fallback covers cases where imapflow hasn't annotated the error (defense in depth).
 */
function isMailboxMissingError(err: unknown): boolean {
  if (!(err instanceof Error)) return false;
  const e = err as Error & { mailboxMissing?: boolean; serverResponseCode?: string };
  if (e.mailboxMissing === true) return true;
  if (e.serverResponseCode === "NONEXISTENT" || e.serverResponseCode === "TRYCREATE") return true;
  const msg = err.message.toLowerCase();
  return (
    msg.includes("no such mailbox") || msg.includes("mailbox doesn't exist") || msg.includes("mailbox does not exist")
  );
}

/**
 * IMAP service for reading emails via Proton Mail Bridge.
 * Each operation creates a fresh connection to avoid stale/idle connection issues.
 */
export class ImapService {
  private config: ImapConfig;
  private debug: boolean;
  private maxAttachmentSize: number;
  private specialFolderResolver = new SpecialFolderResolver();

  constructor(config: ImapConfig) {
    this.config = config;
    this.debug = config.debug || false;
    this.maxAttachmentSize = config.maxAttachmentSize ?? 25 * 1024 * 1024;
  }

  private createClient(): ImapFlow {
    const { host, port } = this.config;
    const client = new ImapFlow({
      host,
      port,
      secure: this.config.secure,
      auth: this.config.auth,
      logger: false,
      connectionTimeout: this.config.connectionTimeout ?? 30_000,
      greetingTimeout: this.config.greetingTimeout,
      socketTimeout: this.config.socketTimeout,
      tls: this.config.tls,
      // Without SSL, insist on STARTTLS before logging in. imapflow otherwise
      // falls back to sending the password in the clear when the server
      // doesn't offer STARTTLS, e.g. another program squatting on Bridge's
      // port. Bridge always offers it.
      doSTARTTLS: this.config.secure ? undefined : true,
    });
    // imapflow reports errors that arrive after connect() has already settled
    // (e.g. a socket timeout mid-way through its post-login session setup) as
    // an 'error' event. With no listener, EventEmitter throws, which surfaces
    // as an unhandled rejection — and index.ts exits the process on those. The
    // operation itself has already rejected by then, so logging is enough.
    client.on("error", (err: Error) => {
      this.log(`[IMAP] Late connection error (${host}:${port}): ${err.message}`);
    });
    // Every operation opens a fresh client and calls connect() first, so this
    // one wrapper is the connection boundary for all of them: refusals,
    // greeting timeouts, TLS mismatches and rejected logins all surface here.
    // Tagging them lets sanitizeErrorMessage name the connection and give
    // advice that fits it (see describeMailError).
    const connect = client.connect.bind(client);
    client.connect = async () => {
      try {
        await connect();
      } catch (error) {
        throw tagMailError(error, { service: "IMAP", host, port });
      }
    };
    return client;
  }

  private log(message: string): void {
    if (this.debug) {
      console.error(message);
    }
  }

  /**
   * Acquire a mailbox lock, translating imapflow's mailbox-missing signals into a
   * uniform "Folder not found: <path>" error. Every folder-taking operation should
   * route through this instead of calling getMailboxLock directly.
   */
  private async lockFolder(client: ImapFlow, folder: string): ReturnType<ImapFlow["getMailboxLock"]> {
    try {
      return await client.getMailboxLock(folder);
    } catch (err) {
      if (isMailboxMissingError(err)) {
        // Only now, with the exact name refused, look for what was meant:
        // "sent" for Sent, "Work" for Folders/Work, another case.
        const res = resolveMailboxName(folder, await ImapService.listEntries(client), "any");
        if (res.path && res.path !== folder) {
          this.log(`[IMAP] "${folder}" resolved to "${res.path}"`);
          return await client.getMailboxLock(res.path);
        }
        throw new Error(`Folder not found: ${folder}.${didYouMean(res.suggestions)}`);
      }
      // A refused SELECT on something LIST still shows — e.g. a namespace
      // container lingering after its last child was deleted — would surface
      // as a bare "Command failed". Say what it is instead.
      const status = (err as { responseStatus?: string }).responseStatus;
      if (status === "NO" || status === "BAD") await this.assertSelectableFolder(folder);
      throw err;
    }
  }

  /** Every listed mailbox's path and special use; empty when LIST fails. */
  private static async listEntries(client: ImapFlow): Promise<MailboxEntry[]> {
    try {
      const listed = await client.list();
      return Array.isArray(listed)
        ? listed.map((mb) => ({
            path: mb.path,
            specialUse: mb.specialUse,
            noSelect: mb.flags instanceof Set && (mb.flags.has("\\Noselect") || mb.flags.has("\\NonExistent")),
          }))
        : [];
    } catch {
      return [];
    }
  }

  /**
   * The real path for a name the server refused, or an error with the
   * closest names. For use after an exact name failed.
   */
  private async resolveOrThrow(client: ImapFlow, name: string, kind: MailboxKind, what: string): Promise<string> {
    const res = resolveMailboxName(name, await ImapService.listEntries(client), kind);
    if (res.path) return res.path;
    throw new Error(`${what} not found: ${name}.${didYouMean(res.suggestions)}`);
  }

  /**
   * Check that each label to add exists, returning their real paths. A label
   * the server doesn't know by that exact name is looked up by name, any
   * case ("labels/work" for Labels/Work); otherwise the error names the
   * closest labels. STATUS throws with mailboxMissing for a missing mailbox,
   * which matters because imapflow's messageCopy only returns false and
   * Bridge's bare "Command failed" would swallow the add.
   */
  private async existingLabels(client: ImapFlow, labels: string[]): Promise<string[]> {
    const paths: string[] = [];
    for (const label of labels) {
      try {
        await client.status(label, { messages: true });
        paths.push(label);
      } catch (err) {
        if (!isMailboxMissingError(err)) throw err;
        const res = resolveMailboxName(label, await ImapService.listEntries(client), "label");
        if (!res.path) {
          throw new Error(
            `Label not found: ${label}.${didYouMean(res.suggestions)} Create it with create_label first.`,
          );
        }
        paths.push(res.path);
      }
    }
    return paths;
  }

  /**
   * The real paths of labels to add, or the error the live add would give
   * for a missing one. For dry runs (QA 2026-11-30 fx52: bulk_update_labels
   * previewed adding a label that doesn't exist).
   */
  async checkLabels(labels: string[]): Promise<string[]> {
    const paths = labels.map(toLabelPath);
    for (const l of paths) validateFolderPath(l);
    const client = this.createClient();
    try {
      await client.connect();
      return await this.existingLabels(client, paths);
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * A bare folder or label name ("Work") as its Folders/ or Labels/ path, so
   * rename_folder and delete_folder accept names like the other tools (QA
   * 2026-11-26). Namespaced paths pass through; ambiguity or a miss is left
   * to the namespace check, with suggestions.
   */
  private async namespacedPath(path: string): Promise<string> {
    if (/^(Folders|Labels)\//i.test(path)) return path;
    if (/^(folders|labels)\/?$/i.test(path.trim())) {
      throw new Error(
        `"${path.trim()}" is a namespace container, not a folder or label: it holds them and can't itself be renamed or deleted. Name one under it (e.g. "${path.trim().replace(/\/$/, "")}/<name>"); run list_folders to see them.`,
      );
    }
    const client = this.createClient();
    try {
      await client.connect();
      const entries = (await ImapService.listEntries(client)).filter((m) => /^(Folders|Labels)\//i.test(m.path));
      const res = resolveMailboxName(path, entries, "any");
      if (res.path) return res.path;
      if (SYSTEM_MAILBOX_NAME.test(path.trim()) || path.includes("/")) {
        throw new Error(
          `"${path}" isn't a folder or label: rename_folder and delete_folder are restricted to the "Folders/" and "Labels/" namespaces to protect system mailboxes such as INBOX.${didYouMean(res.suggestions)}`,
        );
      }
      throw new Error(`Folder or label "${path}" not found.${didYouMean(res.suggestions)}`);
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * After a MOVE into `destination` came back empty because no such mailbox
   * exists, move into the mailbox the caller meant (e.g. "Work" for
   * Folders/Work), re-applying the destination guards to it.
   */
  private async moveIntoResolvedDestination(
    client: ImapFlow,
    source: string,
    uidSet: string,
    destination: string,
  ): Promise<{ result: Awaited<ReturnType<ImapFlow["messageMove"]>>; destination: string }> {
    const resolved = await this.resolveOrThrow(client, destination, "folder", "Destination folder");
    if (resolved === destination) return { result: false, destination };
    assertMoveDestination(source, resolved);
    this.log(`[IMAP] Destination "${destination}" resolved to "${resolved}"`);
    return { result: await client.messageMove(uidSet, resolved, { uid: true }), destination: resolved };
  }

  /**
   * Decide whether a LIST entry is a non-selectable namespace container (e.g.
   * Proton's top-level "Folders" / "Labels" nodes) rather than a real mailbox.
   *
   * The canonical IMAP signal is the `\Noselect` / `\NonExistent` flag
   * (RFC 3501), but three Proton Mail Bridge quirks keep the flag from being
   * authoritative on its own, so it is overridden by positive evidence of
   * selectability:
   *
   *   1. `listed === false` is NOT a selectability signal — it means "appeared
   *      in LSUB but not LIST" (subscription state). Proton surfaces selectable
   *      labels via LSUB with `listed: false`, so that branch is gated on an
   *      *absent* status object — it can only catch a genuine container that
   *      also reports no live counts.
   *   2. The bridge has been observed returning a populated label with BOTH a
   *      `\Noselect`-family flag AND inline STATUS counts (via LIST-STATUS). A
   *      mailbox reporting a live message count is selectable by definition —
   *      you cannot hold messages in something you can't open — so a positive
   *      count overrides the flag.
   *   3. Even at zero messages, a leaf mailbox (`\HasNoChildren`, no nested
   *      mailboxes) that returned a STATUS object is selectable — a STATUS
   *      succeeds only on an openable mailbox. A genuine container carries
   *      `\HasChildren`. So a successful STATUS on a childless mailbox also
   *      overrides a spurious `\Noselect` flag, rescuing an *empty* label the
   *      bridge mis-flags.
   */
  private static computeNoSelect(mb: {
    flags?: Set<string>;
    listed?: boolean;
    status?: { messages?: number };
  }): boolean {
    const flags = mb.flags instanceof Set ? mb.flags : new Set<string>();
    const flagNoSelect = flags.has("\\Noselect") || flags.has("\\NonExistent");
    const hasNoChildren = flags.has("\\HasNoChildren");
    const hasLiveStatus = mb.status !== undefined;
    const hasMessages = (mb.status?.messages ?? 0) > 0;
    // Positive evidence of selectability: a live message count, or a STATUS that
    // succeeded on a mailbox the server *explicitly* marks childless
    // (`\HasNoChildren`). Requiring the explicit flag — rather than the mere
    // absence of `\HasChildren` — keeps genuine containers tagged even on a
    // server that doesn't advertise the CHILDREN extension (RFC 3348) at all:
    // there, neither children flag is present, so the mailbox falls through to
    // the `\Noselect` check instead of being mistaken for a selectable leaf.
    const looksSelectable = hasMessages || (hasNoChildren && hasLiveStatus);
    return !looksSelectable && (flagNoSelect || (mb.listed === false && !hasLiveStatus));
  }

  /**
   * Connect, authenticate and log out — nothing else. Used by the doctor and
   * the check_connection tool to test credentials without touching a mailbox.
   * Rejects with the same tagged errors as every other operation.
   */
  async verifyConnection(): Promise<void> {
    const client = this.createClient();
    try {
      await client.connect();
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * List available mailbox folders with message counts.
   */
  async listFolders(): Promise<FolderInfo[]> {
    this.log("[IMAP] Listing folders");
    const client = this.createClient();
    try {
      await client.connect();
      const mailboxes = await client.list({
        statusQuery: { messages: true, unseen: true },
      });
      return mailboxes.map((mb) => ({
        path: mb.path,
        name: mb.name,
        specialUse: mb.specialUse || "",
        messages: mb.status?.messages ?? 0,
        unseen: mb.status?.unseen ?? 0,
        noSelect: ImapService.computeNoSelect(mb),
      }));
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Throw an actionable error if `folder` is a non-selectable namespace
   * container (Proton's top-level "Folders" / "Labels" nodes).
   *
   * Proton Mail Bridge lets SELECT succeed on these containers and reports them
   * empty, so a read that returns zero results can't tell "genuinely empty
   * mailbox" from "not a mailbox at all" — `list_folders` annotates them, but
   * `list_messages` / `search_messages` / `count_messages` / `folder_stats`
   * would otherwise present them as ordinary empty folders. Callers invoke this
   * ONLY on the zero-result path, so the extra LIST never touches the common
   * case. Uses a fresh short-lived connection to avoid interacting with any
   * mailbox lock the caller is holding. Reuses the same non-selectable
   * determination as `listFolders` via `computeNoSelect`.
   */
  private async assertSelectableFolder(folder: string): Promise<void> {
    let isContainer = false;
    const client = this.createClient();
    try {
      await client.connect();
      const mailboxes = await client.list({ statusQuery: { messages: true, unseen: true } });
      const entry = Array.isArray(mailboxes) ? mailboxes.find((mb) => mb.path === folder) : undefined;
      isContainer = Boolean(entry && ImapService.computeNoSelect(entry));
    } catch {
      // If selectability can't be determined (e.g. LIST failed), don't mask the
      // caller's original empty result with an unrelated error — skip the guard.
      isContainer = false;
    } finally {
      await client.logout().catch(() => {});
    }
    // Throw outside the try so the catch above can't swallow our own signal.
    if (isContainer) {
      throw new Error(
        `"${folder}" is a namespace container, not a selectable mailbox — it holds nested mailboxes but can't store messages. Pick a child mailbox (e.g. "${folder}/<name>"); run list_folders to see what's under it.`,
      );
    }
  }

  /**
   * Resolve special-use folder paths (\Trash, \Junk, \Archive, \Sent, \Drafts) via LIST.
   * Cached after the first call. Opens its own connection.
   */
  async getSpecialFolders(): Promise<SpecialFolders> {
    this.log("[IMAP] Resolving special-use folders");
    const client = this.createClient();
    try {
      await client.connect();
      return await this.specialFolderResolver.resolve(client);
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Sort key for "newest first": the server's INTERNALDATE (when the message
   * arrived in the mailbox), falling back to the Date header. On Proton
   * Bridge, UID order says nothing about age — a synced mailbox can hold
   * May mail at UIDs 7–19 and November mail at UIDs 1 and 21–30 — so every
   * "newest" decision goes through this key, never through UID order.
   */
  private static dateKey(msg: { internalDate?: Date | string; envelope?: { date?: Date | string } }): number {
    return (toDate(msg.internalDate) ?? toDate(msg.envelope?.date))?.getTime() ?? 0;
  }

  /** Newest first by date key, ties broken by higher UID first. */
  private static byDateDesc(a: { key: number; uid: number }, b: { key: number; uid: number }): number {
    return a.key !== b.key ? b.key - a.key : b.uid - a.uid;
  }

  /**
   * Return `uids` ordered newest first by date. Fetches only UID and
   * INTERNALDATE, so it stays cheap on large folders (All Mail).
   */
  async uidsNewestFirst(client: ImapFlow, uids: number[]): Promise<Array<{ uid: number; key: number }>> {
    if (uids.length === 0) return [];
    const rows: Array<{ uid: number; key: number }> = [];
    for await (const msg of client.fetch(uidSet(uids), { uid: true, internalDate: true }, { uid: true })) {
      rows.push({ uid: msg.uid, key: ImapService.dateKey(msg) });
    }
    return rows.sort(ImapService.byDateDesc);
  }

  /**
   * One page of `uids`, newest first by date, starting after `cursor`.
   *
   * The cursor is the (date key, UID) of the last row of the previous page,
   * so pages are contiguous in date order and nothing is skipped or repeated
   * however UIDs relate to dates. (A UID-only cursor — "beforeUid = smallest
   * UID on the page" — silently lost every older message with a higher UID.)
   *
   * Up to INLINE_ENVELOPE_LIMIT candidates are fetched with their envelopes
   * in one round trip; above that, dates are fetched first and envelopes only
   * for the page.
   */
  private async fetchDatePage(
    client: ImapFlow,
    uids: number[],
    limit: number,
    cursor?: PageCursor,
    scope = "",
  ): Promise<MessagePage> {
    const total = uids.length;
    if (total === 0) return { messages: [], total };
    const after = (r: { key: number; uid: number }) =>
      !cursor || r.key < cursor.key || (r.key === cursor.key && r.uid < cursor.uid);

    if (total <= ImapService.INLINE_ENVELOPE_LIMIT) {
      const rows: Array<{ key: number; uid: number; summary: MessageSummary }> = [];
      for await (const msg of client.fetch(
        uids.join(","),
        { uid: true, envelope: true, flags: true, internalDate: true },
        { uid: true },
      )) {
        rows.push({ key: ImapService.dateKey(msg), uid: msg.uid, summary: this.toSummary(msg) });
      }
      const remaining = rows.sort(ImapService.byDateDesc).filter(after);
      const page = remaining.slice(0, limit);
      return {
        messages: page.map((r) => r.summary),
        total,
        nextCursor: remaining.length > limit ? encodeCursor(page[page.length - 1], scope) : undefined,
      };
    }

    const remaining = (await this.uidsNewestFirst(client, uids)).filter(after);
    const page = remaining.slice(0, limit);
    const byUid = new Map<number, MessageSummary>();
    if (page.length) {
      for await (const msg of client.fetch(
        page.map((r) => r.uid).join(","),
        { uid: true, envelope: true, flags: true },
        { uid: true },
      )) {
        byUid.set(msg.uid, this.toSummary(msg));
      }
    }
    return {
      messages: page.map((r) => byUid.get(r.uid)).filter((m): m is MessageSummary => !!m),
      total,
      nextCursor: remaining.length > limit ? encodeCursor(page[page.length - 1], scope) : undefined,
    };
  }

  private static readonly INLINE_ENVELOPE_LIMIT = 500;

  /**
   * Fetch envelopes for the highest `limit` UIDs in `uids` and return them
   * sorted by UID descending.
   *
   * UID order is the order messages were added to this mailbox, which on
   * Bridge is unrelated to their dates (a sync can add old mail last). This
   * selects the top `limit` UIDs *before* fetching, so it touches at most
   * `limit` envelopes and the result is a contiguous UID window. That makes
   * `beforeUid` pagination exact — each page is a clean UID range with no
   * skips or duplicates, even in folders where UID order disagrees with date
   * order (All Mail, or any folder holding moved messages). `search()` returns
   * UIDs in ascending order, so the tail is the highest set.
   */
  private async fetchUidsDescending(client: ImapFlow, uids: number[], limit: number): Promise<MessageSummary[]> {
    if (uids.length === 0) return [];
    const topUids = uids.slice(-limit);
    const messages: MessageSummary[] = [];
    for await (const msg of client.fetch(
      topUids.join(","),
      { uid: true, envelope: true, flags: true },
      { uid: true },
    )) {
      messages.push(this.toSummary(msg));
    }
    messages.sort((a, b) => b.uid - a.uid);
    return messages;
  }

  async listMessages(
    folder: string,
    limit: number,
    beforeUid?: number,
    options?: { includeSnippet?: boolean; sortByUid?: boolean; cursor?: string },
  ): Promise<MessageSummary[]> {
    return (await this.listMessagePage(folder, limit, beforeUid, options)).messages;
  }

  /**
   * List one page of a folder.
   *
   * Default: newest first by date, paged with an opaque `cursor` taken from
   * the previous page's `nextCursor`. `sortByUid`: highest UID first, paged
   * with `beforeUid` (exact, but UID order is not date order on Bridge).
   * `beforeUid` also works as a plain "UID < N" filter in date mode.
   */
  async listMessagePage(
    folder: string,
    limit: number,
    beforeUid?: number,
    options?: { includeSnippet?: boolean; sortByUid?: boolean; cursor?: string },
  ): Promise<MessagePage> {
    validateFolderPath(folder);
    if (options?.cursor !== undefined && options.sortByUid) {
      throw new Error(
        "cursor pages date order and can't be combined with sortByUid: true. To page by UID, pass beforeUid with sortByUid; to page by date, drop sortByUid.",
      );
    }
    // beforeUid narrows the set being paged, so a cursor is only valid with the same one (QA 2026-11-30).
    const scope = `list:${folder}${beforeUid !== undefined ? `:uid<${beforeUid}` : ""}`;
    const cursor = options?.cursor !== undefined ? decodeCursor(options.cursor, scope) : undefined;
    this.log(`[IMAP] Listing messages from ${folder}, limit ${limit}${beforeUid ? `, beforeUid ${beforeUid}` : ""}`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        // No UID is below 1, so there is nothing before it (and "1:0" is not a valid range).
        if (beforeUid !== undefined && beforeUid <= 1) return { messages: [], total: 0 };
        let result: number[] | false | undefined;
        if (beforeUid) {
          result = await client.search({ uid: `1:${beforeUid - 1}` }, { uid: true });
        } else {
          result = await client.search({ all: true }, { uid: true });
        }
        if (!result || result.length === 0) {
          await this.assertSelectableFolder(folder);
          return { messages: [], total: 0 };
        }

        let page: MessagePage;
        if (options?.sortByUid) {
          const messages = await this.fetchUidsDescending(client, result, limit);
          const lowest = messages.length ? messages[messages.length - 1].uid : undefined;
          page = { messages, total: result.length, nextBeforeUid: result.length > limit ? lowest : undefined };
        } else {
          page = await this.fetchDatePage(client, result, limit, cursor, scope);
        }
        if (options?.includeSnippet) {
          await this.attachSnippets(client, page.messages);
        }
        return page;
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Read a single message by UID, including body content.
   *
   * Uses `client.download()` to fetch body parts, which automatically decodes
   * quoted-printable and base64 transfer encodings.
   *
   * Prefers text/plain when available. Falls back to text/html with tags
   * stripped. Pass `preferHtml: true` to get raw HTML instead.
   *
   * Body is truncated to `maxBodyLength` characters (default 50 000), counted
   * in UTF-16 code units like `originalLength`; the cut ends on a grapheme
   * boundary, so it never splits an emoji.
   */
  async readMessage(
    folder: string,
    uid: number,
    options?: { preferHtml?: boolean; maxBodyLength?: number; showHeaders?: boolean; stripUrls?: boolean },
  ): Promise<MessageDetail> {
    validateFolderPath(folder);
    const preferHtml = options?.preferHtml ?? false;
    const maxLen = options?.maxBodyLength ?? DEFAULT_MAX_BODY_LENGTH;
    const showHeaders = options?.showHeaders ?? false;
    const stripUrls = options?.stripUrls ?? false;
    this.log(`[IMAP] Reading message UID ${uid} from ${folder}`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        // Step 1: fetch metadata and structure (no body content yet)
        const fetchOptions: Parameters<typeof client.fetchOne>[1] = {
          uid: true,
          envelope: true,
          flags: true,
          bodyStructure: true,
        };
        if (showHeaders) {
          fetchOptions.headers = [...EXTRA_HEADER_NAMES];
        }
        const msg = await client.fetchOne(String(uid), fetchOptions, { uid: true });

        if (!msg) {
          throw new Error(`Message UID ${uid} not found in ${folder}`);
        }

        const attachments = msg.bodyStructure ? ImapService.extractAttachments(msg.bodyStructure) : [];

        // Step 2: determine which part to download
        let body = "";
        let bodyFormat: "text" | "html-stripped" | "html" = "text";

        const textPartNum = msg.bodyStructure ? findPartNumber(msg.bodyStructure, "text/plain") : undefined;
        const htmlPartNum = msg.bodyStructure ? findPartNumber(msg.bodyStructure, "text/html") : undefined;

        if (preferHtml && htmlPartNum) {
          body = await this.downloadPart(client, uid, htmlPartNum);
          bodyFormat = "html";
        } else if (textPartNum) {
          body = await this.downloadPart(client, uid, textPartNum);
          bodyFormat = "text";
        } else if (htmlPartNum) {
          const rawHtml = await this.downloadPart(client, uid, htmlPartNum);
          body = stripHtml(rawHtml, stripUrls);
          bodyFormat = "html-stripped";
        } else if (msg.bodyStructure) {
          // Fallback: no text/plain or text/html found (e.g. PGP-encrypted).
          // Download part "1" as raw text so we return *something* rather than empty.
          try {
            body = await this.downloadPart(client, uid, "1");
            bodyFormat = "text";
          } catch {
            // Part "1" may not exist or may not be downloadable — leave body empty
          }
        }

        // Step 3: truncate if needed
        let truncated = false;
        let originalLength: number | undefined;
        if (body.length > maxLen) {
          originalLength = body.length;
          body = cutText(body, maxLen);
          truncated = true;
        }

        let extraHeaders: Record<string, string> | undefined;
        if (showHeaders && msg.headers) {
          const raw = Buffer.isBuffer(msg.headers) ? msg.headers.toString("utf-8") : String(msg.headers);
          extraHeaders = parseHeaders(raw, EXTRA_HEADER_NAMES);
        }

        return {
          uid: msg.uid,
          subject: msg.envelope?.subject || "",
          from: formatAddress(msg.envelope?.from),
          to: formatAddress(msg.envelope?.to),
          cc: formatAddress(msg.envelope?.cc),
          bcc: formatAddress(msg.envelope?.bcc),
          date: isoDate(msg.envelope?.date),
          messageId: msg.envelope?.messageId || "",
          flags: msg.flags ? [...msg.flags] : [],
          body,
          bodyFormat,
          truncated,
          originalLength,
          attachments,
          extraHeaders,
        };
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Download a single MIME part as a decoded UTF-8 string.
   */
  private async downloadPart(client: ImapFlow, uid: number, partNumber: string): Promise<string> {
    const { content } = await client.download(String(uid), partNumber, { uid: true });
    if (!content) return ""; // imapflow returns no stream for an empty or missing part
    const chunks: Buffer[] = [];
    for await (const chunk of content) {
      chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk));
    }
    return Buffer.concat(chunks).toString("utf-8");
  }

  /**
   * Build an imapflow SearchObject from a SearchCriteria object.
   * Only the `from`/`to`/`subject`/`body`/`since`/`before`/`seen`/`flagged`
   * subset is used here; larger/smaller/listId are added for bulk operations.
   * hasAttachment is NOT applied at this layer (requires post-filter on bodyStructure).
   */
  private buildSearchQuery(criteria: SearchCriteria): SearchObject {
    // Same-day since/before is silently empty under IMAP's exclusive BEFORE.
    // Throw at the query-build boundary so every caller (search, count, bulk,
    // top_senders) surfaces it the same way.
    assertSinceBeforeNotIdentical(criteria.since, criteria.before);
    assertSizeRange(criteria.larger, criteria.smaller);
    const q: SearchObject = {};
    if (criteria.from) q.from = criteria.from;
    if (criteria.to) q.to = criteria.to;
    if (criteria.subject) q.subject = criteria.subject;
    if (criteria.body) q.body = criteria.body;
    // One day wider than asked: Bridge compares SINCE in local time and
    // BEFORE in UTC, so the exact range is applied afterwards (utcDateFilter).
    if (criteria.since) q.since = shiftDate(criteria.since, -1);
    if (criteria.before) q.before = shiftDate(criteria.before, 1);
    if (criteria.seen !== undefined) q.seen = criteria.seen;
    if (criteria.flagged !== undefined) q.flagged = criteria.flagged;
    if (criteria.larger !== undefined) q.larger = criteria.larger;
    if (criteria.smaller !== undefined) q.smaller = criteria.smaller;
    if (criteria.listId) {
      q.header = { ...(q.header || {}), "List-Id": criteria.listId };
    }
    return q;
  }

  /** Case- and Unicode-normalized text with runs of whitespace collapsed, for subject matching. */
  private static normalizeForMatch(text: string): string {
    return text.normalize("NFKC").toLowerCase().replace(/\s+/g, " ").trim();
  }

  /**
   * Above this many candidates, a subject search first narrows server-side by
   * one ASCII word instead of checking every subject on the client.
   */
  private static readonly SUBJECT_CLIENT_FILTER_LIMIT = 5_000;

  /**
   * Run SearchCriteria as an IMAP SEARCH and return matching UIDs (ascending).
   *
   * Every criteria-based path goes through here — search_messages,
   * count_messages, top_senders and the bulk `match` resolvers — so they all
   * agree on what matches. That matters most for the bulk paths: a search
   * that matched *more* than the caller asked for would delete or move it.
   *
   * Subjects are matched here, not by the server. Proton Mail Bridge compares
   * SEARCH SUBJECT against the raw RFC 2047-encoded header, where spaces are
   * underscores and non-ASCII text is encoded: "retail comeback" never matches
   * "☕ The retail comeback…" (but "retail_comeback" does), and "☕" or "émoji"
   * never match at all. So candidates come from the other criteria and are
   * kept only if their decoded subject contains the query. In very large
   * candidate sets one plain-ASCII word of the query narrows the set
   * server-side first; the decoded-subject check still decides.
   */
  private async searchByCriteria(client: ImapFlow, criteria: SearchCriteria): Promise<number[]> {
    const subject = criteria.subject?.trim();
    const base = this.buildSearchQuery({ ...criteria, subject: undefined });
    const query: SearchObject = Object.keys(base).length ? base : { all: true };
    const inRange = utcDateFilter(criteria.since, criteria.before);
    if (!subject) {
      const found = (await client.search(query, { uid: true })) || [];
      return inRange ? this.keepByInternalDate(client, found, inRange) : found;
    }

    let candidates = (await client.search(query, { uid: true })) || [];
    if (candidates.length > ImapService.SUBJECT_CLIENT_FILTER_LIMIT) {
      const token = subject
        .split(/\s+/)
        .filter((w) => /^[\x21-\x7e]+$/.test(w))
        .sort((a, b) => b.length - a.length)[0];
      if (!token) {
        throw new Error(
          `This folder has more than ${ImapService.SUBJECT_CLIENT_FILTER_LIMIT} messages to check, and the subject "${subject}" has no plain-ASCII word to narrow them down on the server. Add another filter (from, since, before) or include an ASCII word from the subject.`,
        );
      }
      candidates = (await client.search({ ...base, subject: token }, { uid: true })) || [];
    }
    if (candidates.length === 0) return [];

    const needle = ImapService.normalizeForMatch(subject);
    const matched: number[] = [];
    for await (const msg of client.fetch(
      uidSet(candidates),
      { uid: true, envelope: true, internalDate: true },
      { uid: true },
    )) {
      if (inRange && !inRange(msg.internalDate)) continue;
      if (ImapService.normalizeForMatch(msg.envelope?.subject ?? "").includes(needle)) matched.push(msg.uid);
    }
    return matched.sort((a, b) => a - b);
  }

  /** The UIDs whose INTERNALDATE passes `inRange`, ascending. */
  private async keepByInternalDate(
    client: ImapFlow,
    uids: number[],
    inRange: (d: Date | string | undefined) => boolean,
  ): Promise<number[]> {
    if (uids.length === 0) return [];
    const kept: number[] = [];
    for await (const msg of client.fetch(uidSet(uids), { uid: true, internalDate: true }, { uid: true })) {
      if (inRange(msg.internalDate)) kept.push(msg.uid);
    }
    return kept.sort((a, b) => a - b);
  }

  /** Attachment filters are applied to at most this many candidates, newest first by date. */
  private static readonly ATTACHMENT_SCAN_LIMIT = 500;

  /**
   * Search messages in a folder by criteria.
   */
  async searchMessages(
    folder: string,
    criteria: SearchCriteria,
    limit: number,
    options?: { includeSnippet?: boolean; cursor?: string },
  ): Promise<MessageSummary[]> {
    return (await this.searchMessagePage(folder, criteria, limit, options)).messages;
  }

  /**
   * One page of search results, newest first by date; page on with
   * `nextCursor`, as for listMessagePage.
   *
   * Attachment filters need each candidate's MIME structure, so they are
   * checked on the newest ATTACHMENT_SCAN_LIMIT candidates by date and the
   * page reports `scanLimited` when older candidates went unchecked.
   */
  async searchMessagePage(
    folder: string,
    criteria: SearchCriteria,
    limit: number,
    options?: { includeSnippet?: boolean; cursor?: string },
  ): Promise<MessagePage & { scanLimited?: boolean }> {
    validateFolderPath(folder);
    const scope = `search:${folder}:${JSON.stringify(criteria, Object.keys(criteria).sort())}`;
    const cursor = options?.cursor !== undefined ? decodeCursor(options.cursor, scope) : undefined;
    this.log(`[IMAP] Searching in ${folder}`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        const attachmentFilter =
          criteria.hasAttachment !== undefined || criteria.attachmentName || criteria.attachmentType;
        const result = await this.searchByCriteria(client, {
          ...criteria,
          // Not native IMAP; applied below from each message's MIME structure.
          hasAttachment: undefined,
          attachmentName: undefined,
          attachmentType: undefined,
        });
        if (result.length === 0) {
          await this.assertSelectableFolder(folder);
          return { messages: [], total: 0 };
        }

        let uids = result;
        let scanLimited = false;
        if (attachmentFilter) {
          let candidates = result;
          if (result.length > ImapService.ATTACHMENT_SCAN_LIMIT) {
            candidates = (await this.uidsNewestFirst(client, result))
              .slice(0, ImapService.ATTACHMENT_SCAN_LIMIT)
              .map((r) => r.uid);
            scanLimited = true;
          }
          const nameNeedle = criteria.attachmentName?.toLowerCase();
          const typeNeedle = criteria.attachmentType?.toLowerCase();
          const matched: number[] = [];
          for await (const msg of client.fetch(
            candidates.join(","),
            { uid: true, bodyStructure: true },
            { uid: true },
          )) {
            const parts = msg.bodyStructure
              ? ImapService.extractAttachments(msg.bodyStructure as MessageStructureObject)
              : [];
            if (ImapService.matchesAttachmentFilter(parts, criteria.hasAttachment, nameNeedle, typeNeedle)) {
              matched.push(msg.uid);
            }
          }
          uids = matched.sort((a, b) => a - b);
          if (uids.length === 0) return { messages: [], total: 0, scanLimited };
        }

        const page = await this.fetchDatePage(client, uids, limit, cursor, scope);
        if (options?.includeSnippet) {
          await this.attachSnippets(client, page.messages);
        }
        return { ...page, scanLimited };
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * The attachment filters, over the same parts read_message and
   * list_attachments show:
   *  - hasAttachment counts real attachments only, not inline parts (a
   *    newsletter's logo and banner images don't make it "have attachments");
   *    `false` selects messages without one.
   *  - attachmentName / attachmentType match any part, inline included, so a
   *    file shown in read_message can always be found by its name or type.
   */
  private static matchesAttachmentFilter(
    parts: AttachmentMeta[],
    hasAttachment: boolean | undefined,
    nameNeedle: string | undefined,
    typeNeedle: string | undefined,
  ): boolean {
    if (hasAttachment !== undefined && parts.some((p) => !p.inline) !== hasAttachment) return false;
    if (!nameNeedle && !typeNeedle) return true;
    return parts.some(
      (p) =>
        (!nameNeedle || p.filename.toLowerCase().includes(nameNeedle)) &&
        (!typeNeedle || p.contentType.toLowerCase().startsWith(typeNeedle)),
    );
  }

  /**
   * The labels a message carries. Bridge exposes labels only as Labels/*
   * mailboxes, not as flags, so this searches each one for the Message-ID:
   * one SELECT + SEARCH per label, which is why read_message only does it on
   * request (QA 2026-11-25 pain point 9).
   */
  async labelsForMessage(messageId: string): Promise<string[]> {
    if (!messageId) return [];
    const client = this.createClient();
    try {
      await client.connect();
      const labels = (await ImapService.listEntries(client)).map((m) => m.path).filter((p) => /^labels\/./i.test(p));
      const found: string[] = [];
      for (const label of labels) {
        try {
          const lock = await client.getMailboxLock(label, { readOnly: true });
          try {
            const hits = await client.search({ header: { "Message-ID": messageId } }, { uid: true });
            if (hits && hits.length) found.push(label);
          } finally {
            lock.release();
          }
        } catch {
          // A label that can't be opened can't be checked; skip it.
        }
      }
      return found;
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * A message's raw source and its envelope (decoded subject and addresses,
   * Bcc included), for sending a saved draft.
   */
  async fetchMessageSource(
    folder: string,
    uid: number,
  ): Promise<{
    source: Buffer;
    subject: string;
    from: string;
    to: string;
    cc: string;
    bcc: string;
    messageId: string;
  }> {
    validateFolderPath(folder);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        const msg = await client.fetchOne(String(uid), { uid: true, envelope: true, source: true }, { uid: true });
        if (!msg || !msg.source) throw new Error(`Message UID ${uid} not found in ${folder}`);
        const env = msg.envelope;
        return {
          source: msg.source,
          subject: env?.subject ?? "",
          from: formatAddress(env?.from),
          to: formatAddress(env?.to),
          cc: formatAddress(env?.cc),
          bcc: formatAddress(env?.bcc),
          messageId: env?.messageId ?? "",
        };
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Summaries (date, sender, subject) of up to `max` of `uids`, newest first,
   * so a dry-run can show what it would touch instead of bare UIDs.
   */
  async describeUids(folder: string, uids: number[], max = 50): Promise<MessageSummary[]> {
    validateFolderPath(folder);
    if (uids.length === 0) return [];
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        return (await this.fetchDatePage(client, uids, max)).messages;
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Resolve UIDs from a SearchCriteria object by running an IMAP SEARCH.
   * Used as the `match` path for bulk operations.
   * Rejects `hasAttachment` since that filter requires fetching bodyStructure.
   */
  async resolveUidsFromCriteria(folder: string, criteria: SearchCriteria): Promise<number[]> {
    if (criteria.hasAttachment !== undefined || criteria.attachmentName || criteria.attachmentType) {
      throw new Error(
        "Attachment-based filters (`hasAttachment`, `attachmentName`, `attachmentType`) are only supported by search_messages, not bulk match criteria. " +
          "Use search_messages first and pass the resulting UIDs to the bulk operation.",
      );
    }
    validateFolderPath(folder);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        return await this.searchByCriteria(client, criteria);
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Resolve `match` criteria to UIDs via SEARCH, then re-validate the survivors
   * with a FETCH-based existence pass. Filters out phantom UIDs that SEARCH
   * still surfaces after a recent move/delete — Proton Mail Bridge's SEARCH
   * index lags FETCH by ~1–2s after a mutation, so a back-to-back dry-run on
   * the same criteria in the same session can list UIDs that have already
   * left the folder.
   *
   * Used by bulk-op dry-run paths in `src/index.ts` so previews converge with
   * the FETCH-authoritative semantics of the live bulk operations. Without
   * this pipeline the preview overstated impact and listed cascade victims as
   * still-present, which is the primary reason an agent runs a dry-run in the
   * first place.
   */
  async resolveAndFilterUidsFromCriteria(folder: string, criteria: SearchCriteria): Promise<number[]> {
    const searchResults = await this.resolveUidsFromCriteria(folder, criteria);
    if (searchResults.length === 0) return [];
    const { existing } = await this.filterExistingUids(folder, searchResults);
    return existing;
  }

  /**
   * Estimate the decoded (real file) size from the IMAP-reported encoded octet
   * count. IMAP reports the size of the part *as encoded*. For base64 that's
   * inflated: standard MIME wraps base64 at 76 chars + CRLF (78 chars/line) and
   * every 4 encoded chars decode to 3 bytes, so decoded ≈ encoded × (76/78) ×
   * (3/4). **Approximate, not exact (±~2 bytes):** final-line padding and any
   * non-standard line wrapping shift the true count either direction — it is NOT
   * a strict floor (observed both +1 over and −2 under the saved size on real
   * Proton attachments). Close enough for display/budgeting, never byte-exact;
   * the real count only comes from actually decoding the part. Non-base64
   * encodings (7bit/8bit/binary, and ~quoted-printable) have encoded ≈ decoded,
   * so we pass them through unchanged.
   */
  static decodedSizeEstimate(encodedSize: number, encoding?: string): number {
    if (encoding?.toLowerCase() === "base64") {
      // Math.floor over the 4→3 ratio. This is an estimate, not exact: it lands
      // within ~2 bytes of the real decoded size but can fall on either side of
      // it (observed +1 over and −2 under on real attachments), since
      // the true count depends on padding and exact line wrapping we don't have
      // without the bytes. Close enough for display/budgeting; surfaced with `~`.
      // A part shorter than one line has no line breaks to discount: 4 chars
      // -> 3 bytes. Scaling it by 76/78 showed a 3-byte file as ~2 (QA
      // 2026-11-27). Longer parts keep the wrapped-line estimate, which
      // matched sizes observed on Bridge exactly.
      if (encodedSize < 78) return Math.floor((encodedSize * 3) / 4);
      return Math.floor((encodedSize * 76 * 3) / (78 * 4));
    }
    return encodedSize;
  }

  /**
   * Collect a message's file parts: everything read_message and
   * list_attachments show, and what the search filters match against.
   *
   * A leaf part counts when it is marked `attachment`, or carries a filename
   * (Content-Disposition filename or Content-Type name) and isn't the text
   * body, or is a non-text `inline` part such as an embedded image. Embedded
   * parts are flagged `inline` so callers can tell a logo in the body from a
   * file someone attached.
   */
  private static extractAttachments(structure: MessageStructureObject): AttachmentMeta[] {
    const attachments: AttachmentMeta[] = [];
    const type = (structure.type || "").toLowerCase();
    const filename = structure.dispositionParameters?.filename || structure.parameters?.name;
    const isLeaf = !structure.childNodes?.length && !type.startsWith("multipart/");
    const isBodyText = (type === "text/plain" || type === "text/html") && !filename;
    const counts =
      isLeaf &&
      (structure.disposition === "attachment" ||
        (!!filename && !isBodyText) ||
        (structure.disposition === "inline" && !!type && !type.startsWith("text/")));

    if (counts) {
      const encodedSize = structure.size || 0;
      attachments.push({
        partNumber: structure.part || "",
        // Sender-controlled and printed outside the untrusted-content fence:
        // one line, no path, no bidi tricks (release review 2026-11-30).
        filename: filename ? sanitizeFilename(filename) : "unnamed",
        contentType: /^[\w.+-]+\/[\w.+-]+/.exec(structure.type ?? "")?.[0] ?? "application/octet-stream",
        size: ImapService.decodedSizeEstimate(encodedSize, structure.encoding),
        encodedSize,
        // Embedded in the body: marked inline, or unmarked and nameless. An
        // unmarked part with a filename is a file someone attached.
        inline: structure.disposition === "inline" || (!structure.disposition && !filename),
      });
    }

    if (structure.childNodes) {
      for (const child of structure.childNodes) {
        attachments.push(...ImapService.extractAttachments(child));
      }
    }

    return attachments;
  }

  /**
   * Download an attachment by part number. Returns base64-encoded content.
   *
   * Pre-checks both the UID and the partNumber against the message's bodyStructure
   * so callers get actionable errors ("Part 42 not found on UID 7 ...; known parts: [2]")
   * instead of imapflow's opaque "Command failed" when the part doesn't exist.
   */
  async downloadAttachment(
    folder: string,
    uid: number,
    partNumber: string,
    options: { maxInlineBytes?: number; downloadDirConfigured?: boolean } = {},
  ): Promise<{ content: string; contentType: string; filename: string }> {
    validateFolderPath(folder);
    validatePartNumber(partNumber);
    this.log(`[IMAP] Downloading attachment part ${partNumber} from UID ${uid} in ${folder}`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        // Pre-check: fetch bodyStructure, verify UID exists and partNumber is a known attachment.
        const msg = await client.fetchOne(String(uid), { uid: true, bodyStructure: true }, { uid: true });
        if (!msg) {
          throw new Error(`Message UID ${uid} not found in ${folder}`);
        }
        const knownAttachments = msg.bodyStructure ? ImapService.extractAttachments(msg.bodyStructure) : [];
        const matchedPart = knownAttachments.find((a) => a.partNumber === partNumber);
        if (!matchedPart) {
          const known = knownAttachments.map((a) => a.partNumber).join(", ") || "(none)";
          throw new Error(`Part ${partNumber} not found on UID ${uid} in ${folder}; known parts: [${known}]`);
        }
        // Pre-flight size check: when the caller intends to return the bytes
        // inline (no saveTo), an oversized base64 payload will blow most agent
        // token caps. We compare the *encoded* size — that's what the inline
        // base64 response actually costs on the wire — not the decoded file
        // size. The threshold is approximate; the MCP transport applies its own
        // per-response token ceiling on top. Refuse before the download instead
        // of emitting base64 the caller's framework will reject.
        if (options.maxInlineBytes && matchedPart.encodedSize > options.maxInlineBytes) {
          // Short enough not to be cut off by error truncation, and only
          // telling the caller to configure a folder when none is set
          // (QA 2026-11-27).
          throw new Error(
            `Attachment is ~${matchedPart.size} bytes, too large to return inline (limit ${options.maxInlineBytes} bytes base64-encoded). ` +
              (options.downloadDirConfigured
                ? "Pass `saveTo` (a file name inside ALLOW_FILE_DOWNLOAD_DIR) to save it to disk instead."
                : "Ask the user to set ALLOW_FILE_DOWNLOAD_DIR to a folder, then pass `saveTo` to save it there."),
          );
        }

        const { meta, content } = await client.download(String(uid), partNumber, { uid: true });
        if (!content) throw new Error(`MIME part ${partNumber} of UID ${uid} in ${folder} has no content.`);
        const chunks: Buffer[] = [];
        let totalSize = 0;
        for await (const chunk of content) {
          const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
          totalSize += buf.length;
          if (totalSize > this.maxAttachmentSize) {
            content.destroy?.();
            throw new Error(`Attachment exceeds maximum size of ${this.maxAttachmentSize} bytes`);
          }
          chunks.push(buf);
        }
        const fullBuffer = Buffer.concat(chunks);
        return {
          content: fullBuffer.toString("base64"),
          // The part's own headers, decoded: sanitized like extractAttachments'
          // names, since tool output prints them (release review 2026-11-30).
          contentType: /^[\w.+-]+\/[\w.+-]+/.exec(meta?.contentType ?? "")?.[0] ?? "application/octet-stream",
          filename: meta?.filename ? sanitizeFilename(meta.filename) : "unnamed",
        };
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Confirm a UID resolves to a message in the current mailbox lock.
   * IMAP STORE/DELETE/MOVE silently succeed against missing UIDs, so callers must
   * pre-check or risk reporting false success.
   */
  private async assertUidExists(client: ImapFlow, folder: string, uid: number): Promise<void> {
    const exists = await client.fetchOne(String(uid), { uid: true }, { uid: true });
    if (!exists) {
      throw new Error(`Message UID ${uid} not found in ${folder}`);
    }
  }

  /**
   * Resolve which of the requested UIDs currently exist in the open mailbox.
   *
   * Uses FETCH rather than SEARCH because IMAP SEARCH on Proton Mail Bridge can
   * lag the live mailbox state (server-side index propagation), which produced
   * spurious `notFound` entries even when the message was about to be successfully
   * mutated. FETCH operates on per-message state and only yields existing UIDs,
   * so the returned set is authoritative for accounting purposes.
   */
  private async existingUidSet(client: ImapFlow, uids: number[]): Promise<Set<number>> {
    if (uids.length === 0) return new Set();
    const existing = new Set<number>();
    for await (const msg of client.fetch(uidSet(uids), { uid: true }, { uid: true })) {
      existing.add(msg.uid);
    }
    return existing;
  }

  /**
   * Partition an explicit UID list into `existing` and `notFound` using the
   * same FETCH-based pre-check that `bulkMove` / `bulkDelete` / `bulkUpdateFlags`
   * use at execution time. Used by the bulk-tool dry-run handlers so a preview
   * matches the live operation's `notFound` accounting — previously the dry-run
   * trusted the caller-supplied list verbatim, inflating the impact count and
   * omitting phantom UIDs.
   */
  async filterExistingUids(folder: string, uids: number[]): Promise<{ existing: number[]; notFound: number[] }> {
    validateFolderPath(folder);
    if (uids.length === 0) return { existing: [], notFound: [] };
    this.log(`[IMAP] Filtering ${uids.length} candidate UIDs in ${folder} for existence`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        const existingSet = await this.existingUidSet(client, uids);
        return {
          existing: uids.filter((u) => existingSet.has(u)),
          notFound: uids.filter((u) => !existingSet.has(u)),
        };
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Move a message to a different folder.
   */
  /**
   * Bridge's identity for a message (X-Pm-Internal-Id). Mailbox copies of
   * one message share it; separate messages with the same Message-ID, such
   * as alias deliveries or a self-sent message's Sent and received copies,
   * don't (confirmed with a live header probe, 2026-11-26). Undefined when
   * the header is missing, e.g. on a non-Bridge server.
   */
  private async internalIds(client: ImapFlow, uids: number[]): Promise<Map<number, string>> {
    const ids = new Map<number, string>();
    if (uids.length === 0) return ids;
    for await (const msg of client.fetch(uidSet(uids), { uid: true, headers: ["x-pm-internal-id"] }, { uid: true })) {
      const id = parseInternalId(msg.headers);
      if (id) ids.set(msg.uid, id);
    }
    return ids;
  }

  /**
   * Same-message copies of (folder, uid) in `folders`: candidates found by
   * Message-ID, kept only if their X-Pm-Internal-Id matches. Never matches on
   * Message-ID alone.
   */
  private async sameMessageCopies(folder: string, uid: number, folders: string[]): Promise<MailboxCopy[]> {
    const client = this.createClient();
    try {
      await client.connect();
      let messageId: string | undefined;
      let id: string | undefined;
      const lock = await this.lockFolder(client, folder);
      try {
        const msg = await client.fetchOne(String(uid), { uid: true, envelope: true }, { uid: true });
        if (!msg) throw new Error(`Message UID ${uid} not found in ${folder}`);
        messageId = msg.envelope?.messageId;
        id = (await this.internalIds(client, [uid])).get(uid);
      } finally {
        lock.release();
      }
      if (!messageId || !id) return [];
      const copies: MailboxCopy[] = [];
      for (const other of folders) {
        if (other === folder) continue;
        let otherLock;
        try {
          otherLock = await client.getMailboxLock(other);
        } catch {
          continue;
        }
        try {
          const hits = (await client.search({ header: { "Message-ID": messageId } }, { uid: true })) || [];
          for (const [u, otherId] of await this.internalIds(client, hits)) {
            if (otherId === id) copies.push({ folder: other, uid: u });
          }
        } finally {
          otherLock.release();
        }
      }
      return copies;
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * For a message in INBOX or Sent, the same message's copy in the other one.
   * Only the same Proton message (same X-Pm-Internal-Id) counts: a self-sent
   * message's Sent and received copies are two messages, and acting on one
   * doesn't change the other. Advisory; never blocks the action.
   */
  async findCounterpartCopy(folder: string, uid: number): Promise<MailboxCopy | undefined> {
    try {
      const sent = (await this.getSpecialFolders()).sent ?? "Sent";
      const other = folder.toUpperCase() === "INBOX" ? sent : folder === sent ? "INBOX" : undefined;
      if (!other) return undefined;
      return (await this.sameMessageCopies(folder, uid, [other]))[0];
    } catch {
      return undefined;
    }
  }

  /**
   * findCounterpartCopy for a bulk selection, on one connection: the same
   * messages' copies in the other of INBOX and Sent. Checks the first `cap`
   * UIDs (`checked` says how many). Advisory; never blocks the action
   * (QA 2026-11-30 Pace: bulk_move from INBOX silently took a Sent copy along).
   */
  async findCounterpartCopies(
    folder: string,
    uids: number[],
    cap = 50,
  ): Promise<{ copies: MailboxCopy[]; checked: number }> {
    const none = { copies: [], checked: 0 };
    try {
      const sent = (await this.getSpecialFolders()).sent ?? "Sent";
      const other = folder.toUpperCase() === "INBOX" ? sent : folder === sent ? "INBOX" : undefined;
      if (!other || uids.length === 0) return none;
      const checked = uids.slice(0, cap);
      const client = this.createClient();
      try {
        await client.connect();
        const ids = new Set<string>();
        const messageIds = new Set<string>();
        const lock = await this.lockFolder(client, folder);
        try {
          for await (const msg of client.fetch(
            uidSet(checked),
            { uid: true, envelope: true, headers: ["x-pm-internal-id"] },
            { uid: true },
          )) {
            const id = parseInternalId(msg.headers);
            if (id && msg.envelope?.messageId) {
              ids.add(id);
              messageIds.add(msg.envelope.messageId);
            }
          }
        } finally {
          lock.release();
        }
        const copies: MailboxCopy[] = [];
        if (messageIds.size === 0) return { copies, checked: checked.length };
        const otherLock = await client.getMailboxLock(other);
        try {
          const hits = new Set<number>();
          for (const messageId of messageIds) {
            for (const u of (await client.search({ header: { "Message-ID": messageId } }, { uid: true })) || []) {
              hits.add(u);
            }
          }
          for (const [u, id] of await this.internalIds(client, [...hits])) {
            if (ids.has(id)) copies.push({ folder: other, uid: u });
          }
        } finally {
          otherLock.release();
        }
        return { copies, checked: checked.length };
      } finally {
        await client.logout().catch(() => {});
      }
    } catch {
      return none;
    }
  }

  /**
   * The real folder and UID of a message seen through All Mail or Starred,
   * or undefined when it is in no folder at all (only in All Mail, which
   * 1.x's folder deletes and permanent deletes left behind). Bridge refuses
   * moves and expunges out of those views (QA 2026-11-26), so actions start
   * from the storage folder, or file a folderless message with fileFromView.
   */
  async resolveRealCopy(folder: string, uid: number): Promise<MailboxCopy | undefined> {
    const client = this.createClient();
    let candidates: string[];
    try {
      await client.connect();
      candidates = (await ImapService.listEntries(client)).filter((m) => !isViewMailbox(m)).map((m) => m.path);
    } finally {
      await client.logout().catch(() => {});
    }
    return (await this.sameMessageCopies(folder, uid, candidates))[0];
  }

  /**
   * A move/delete destination as the server spells it ("Work" ->
   * Folders/Work, "archive" -> Archive), checked by the move guards. Used on
   * the All Mail / Starred path, where the move itself can't resolve it.
   */
  async resolveDestination(destination: string): Promise<string> {
    validateFolderPath(destination);
    assertFolderDestination(destination);
    const client = this.createClient();
    try {
      await client.connect();
      const entries = await ImapService.listEntries(client);
      // No LIST (it failed): leave the name to the move, which checks it.
      if (entries.length === 0) return destination;
      if (entries.some((m) => m.path === destination && !m.noSelect)) return destination;
      const resolved = await this.resolveOrThrow(client, destination, "folder", "Destination folder");
      assertFolderDestination(resolved);
      return resolved;
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * What a move or delete of an All Mail / Starred UID into `destination`
   * will do, without doing it: act on its real copy, nothing (the real copy
   * is already there), or file it (it's in no folder). Dry runs use this so
   * they predict the live run.
   */
  async planFromView(
    folder: string,
    uid: number,
    destination: string,
  ): Promise<{ kind: "real" | "already" | "folderless"; copy?: MailboxCopy }> {
    const real = await this.resolveRealCopy(folder, uid);
    if (!real) return { kind: "folderless" };
    return { kind: real.folder === destination ? "already" : "real", copy: real };
  }

  /**
   * What move_message / delete_message would do, without doing it. Runs the
   * live path's checks in the same order (folder, destination, existence;
   * All Mail and Starred through planFromView), so a dry run fails where the
   * live run would and otherwise predicts it (QA 2026-11-30).
   */
  async previewMessageAction(
    folder: string,
    uid: number,
    action: { kind: "move"; destination: string } | { kind: "trash" } | { kind: "permanent" },
  ): Promise<MessageActionPlan> {
    validateFolderPath(folder);
    const trash = (await this.getSpecialFolders()).trash ?? "Trash";
    let target = trash;
    if (action.kind === "move") {
      validateFolderPath(action.destination);
      if (!isAggregateView(folder)) assertMoveDestination(folder, action.destination);
      target = await this.resolveDestination(action.destination);
      if (!isAggregateView(folder)) assertMoveDestination(folder, target);
    }
    const inTrash = folder.toLowerCase() === trash.toLowerCase() || folder.toLowerCase() === "trash";
    // The live soft delete refuses a Trash source before looking the UID up.
    if (action.kind === "trash" && inTrash && !isAggregateView(folder)) {
      return { uid, from: folder, target: trash, already: true };
    }
    const [row] = await this.describeUids(folder, [uid], 1);
    if (!row) throw new Error(`Message UID ${uid} not found in ${folder}`);
    if (isAggregateView(folder)) {
      const plan = await this.planFromView(folder, uid, target);
      return {
        uid,
        row,
        from: plan.copy?.folder ?? folder,
        target,
        already: plan.kind === "already" && action.kind !== "permanent",
        viaTrash: action.kind === "permanent" && plan.kind !== "already",
        viewCopy: plan.copy,
        folderless: plan.kind === "folderless",
      };
    }
    return {
      uid,
      row,
      from: folder,
      target,
      viaTrash: action.kind === "permanent" && !inTrash,
      counterpart: action.kind === "permanent" ? undefined : await this.findCounterpartCopy(folder, uid),
    };
  }

  /**
   * Carry out planFromView for a move into `destination` (already resolved):
   * moves the real copy, reports one already there, or files a folderless
   * message. Returns where the message is now.
   */
  async moveFromView(
    folder: string,
    uid: number,
    destination: string,
  ): Promise<{ kind: "moved" | "already" | "filed"; copy: MailboxCopy }> {
    const plan = await this.planFromView(folder, uid, destination);
    if (plan.kind === "already") return { kind: "already", copy: plan.copy! };
    if (plan.kind === "folderless") return { kind: "filed", copy: await this.fileFromView(folder, uid, destination) };
    const moved = await this.moveMessage(plan.copy!.folder, plan.copy!.uid, destination);
    if (!moved.success) throw new Error(`the server didn't confirm moving it from ${plan.copy!.folder}`);
    return { kind: "moved", copy: { folder: moved.destination, uid: moved.newUid ?? 0 } };
  }

  /**
   * Delete an All Mail / Starred UID: to Trash, or for good (through Trash).
   * Acts on the real copy, or files a folderless message into Trash first.
   */
  async deleteFromView(
    folder: string,
    uid: number,
    permanent: boolean,
  ): Promise<{ kind: "moved" | "already" | "filed" | "deleted"; copy: MailboxCopy }> {
    const trash = (await this.getSpecialFolders()).trash ?? "Trash";
    if (!permanent) return this.moveFromView(folder, uid, trash);
    const plan = await this.planFromView(folder, uid, trash);
    const from = plan.copy ?? (await this.fileFromView(folder, uid, trash));
    const result = await this.permanentlyDelete(from.folder, [from.uid]);
    if (result.failed.length || result.notFound.length) {
      throw new Error(`the server didn't confirm it was deleted from ${result.trash}`);
    }
    return { kind: "deleted", copy: from };
  }

  /**
   * File a message that is in no folder: COPY it from the view into
   * `destination` and confirm, by X-Pm-Internal-Id, that the same message
   * arrived. A live probe (2026-11-27) showed Bridge accepts this COPY and
   * keeps the message's identity. Returns its UID there.
   */
  async fileFromView(folder: string, uid: number, destination: string): Promise<MailboxCopy> {
    validateFolderPath(destination);
    assertFolderDestination(destination);
    const client = this.createClient();
    try {
      await client.connect();
      let id: string | undefined;
      let messageId: string | undefined;
      let copied: Awaited<ReturnType<ImapFlow["messageCopy"]>>;
      const lock = await this.lockFolder(client, folder);
      try {
        const msg = await client.fetchOne(
          String(uid),
          { uid: true, envelope: true, headers: ["x-pm-internal-id"] },
          { uid: true },
        );
        if (!msg) throw new Error(`Message UID ${uid} not found in ${folder}`);
        id = parseInternalId(msg.headers);
        messageId = msg.envelope?.messageId;
        copied = await client.messageCopy(String(uid), destination, { uid: true });
      } finally {
        lock.release();
      }
      if (copied === false) {
        // Seen live (2026-11-30): a message deleted moments earlier stays
        // listed in All Mail, but the server refuses to copy it.
        throw new Error(
          `Couldn't file UID ${uid} from ${folder} into ${destination}: the server refused the copy. If it was just deleted or moved, ${folder} can keep listing it for a minute or two; list ${folder} again before retrying.`,
        );
      }
      const mapped = copied.uidMap?.get(uid);
      const destLock = await this.lockFolder(client, destination);
      try {
        const candidates =
          mapped !== undefined
            ? [mapped]
            : messageId
              ? (await client.search({ header: { "Message-ID": messageId } }, { uid: true })) || []
              : [];
        const ids = await this.internalIds(client, candidates);
        const match = candidates.find((u) => !id || ids.get(u) === id);
        if (match === undefined) {
          throw new Error(
            `Copied UID ${uid} into ${destination}, but couldn't confirm it arrived there. Check ${destination}.`,
          );
        }
        return { folder: destination, uid: match };
      } finally {
        destLock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  async moveMessage(folder: string, uid: number, destination: string): Promise<MoveResult> {
    validateFolderPath(folder);
    validateFolderPath(destination);
    assertMoveDestination(folder, destination);
    this.log(`[IMAP] Moving UID ${uid} from ${folder} to ${destination}`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        await this.assertUidExists(client, folder, uid);
        let result = await client.messageMove(String(uid), destination, { uid: true });
        if (result === false) {
          // imapflow's messageMove swallows the COPY error (copy.js:42-46) and just returns
          // false. Probe with status() — it throws with mailboxMissing when the mailbox
          // doesn't exist — and then move into the mailbox the caller meant, or say what's there.
          let missing = false;
          try {
            await client.status(destination, { messages: true });
          } catch (err) {
            missing = isMailboxMissingError(err);
          }
          if (missing) {
            ({ result, destination } = await this.moveIntoResolvedDestination(
              client,
              folder,
              String(uid),
              destination,
            ));
          }
          if (result === false) return { success: false, destination };
        }
        const newUid = result.uidMap?.get(uid);
        return { success: true, newUid, destination };
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Permanently delete a message.
   */
  async deleteMessage(folder: string, uid: number): Promise<boolean> {
    validateFolderPath(folder);
    this.log(`[IMAP] Deleting UID ${uid} from ${folder}`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        await this.assertUidExists(client, folder, uid);
        const ok = await client.messageDelete(String(uid), { uid: true });
        // messageDelete is STORE +\Deleted then EXPUNGE. If the expunge was
        // refused, don't leave the message marked \Deleted (QA 2026-11-26).
        if (!ok) await client.messageFlagsRemove(String(uid), ["\\Deleted"], { uid: true }).catch(() => {});
        return ok;
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Add and/or remove flags on a message, then verify the result with a post-STORE
   * FETCH and partition by what actually took effect.
   *
   * Proton Mail Bridge has been observed to silently drop user keywords (e.g.
   * "Important_Tag") on STORE: `messageFlagsAdd` returns success but the
   * keyword does not show up on subsequent FETCH. The post-STORE verify here
   * catches that and reports the unrequested-but-still-missing flags in
   * `notApplied`, mirroring the `update_message_labels` response shape.
   *
   * System flag \Recent is server-managed and will also be reported in
   * notApplied if a caller asks for it — that's the correct signal.
   */
  async updateFlags(
    folder: string,
    uid: number,
    flagsToAdd: string[],
    flagsToRemove: string[],
  ): Promise<{ added: string[]; removed: string[]; notApplied: string[] }> {
    validateFolderPath(folder);
    this.log(`[IMAP] Updating flags for UID ${uid} in ${folder}`);
    assertNoFlagOverlap(flagsToAdd, flagsToRemove);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        await this.assertUidExists(client, folder, uid);
        if (flagsToAdd.length > 0) {
          await client.messageFlagsAdd(String(uid), flagsToAdd, { uid: true });
        }
        if (flagsToRemove.length > 0) {
          await client.messageFlagsRemove(String(uid), flagsToRemove, { uid: true });
        }

        // Post-STORE verify: refetch flags and partition requested operations.
        const verified = await client.fetchOne(String(uid), { uid: true, flags: true }, { uid: true });
        const actual = new Set<string>(verified && verified.flags ? [...verified.flags] : []);
        const added: string[] = [];
        const removed: string[] = [];
        const notApplied: string[] = [];
        for (const f of flagsToAdd) (actual.has(f) ? added : notApplied).push(f);
        for (const f of flagsToRemove) (actual.has(f) ? notApplied : removed).push(f);
        return { added, removed, notApplied };
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Add and/or remove Proton labels on a message.
   *
   * Proton labels live in the "Labels/" IMAP namespace and are additive (the
   * underlying message stays in its source folder). Mechanics:
   *  - Add a label: pre-check the label mailbox exists via `status()`, then
   *    IMAP `COPY` from the source folder to `Labels/<name>`. The source UID
   *    is unchanged; a new UID is assigned in the label mailbox.
   *  - Remove a label: locate the message in the label mailbox by its
   *    `Message-ID` header, then `messageDelete` that UID (removes only the
   *    label, leaves the message in its source folder intact).
   *
   * Adds are strict: a missing label throws `Label not found: <path>`. The
   * status() pre-check is required because imapflow's `messageCopy` returns
   * `false` (rather than throws) on a missing destination, and Proton Mail
   * Bridge returns a bare "Command failed" without the `mailboxMissing`
   * signal — both of which would silently swallow the add otherwise.
   *
   * Removals are idempotent: removing a label that isn't applied, or that
   * doesn't exist as a mailbox at all, is a no-op. The return value reports
   * which removes did vs. didn't take effect so callers don't mislead users.
   */
  async updateLabels(
    folder: string,
    uid: number,
    labelsToAdd: string[],
    labelsToRemove: string[],
  ): Promise<{ added: string[]; removed: string[]; notApplied: string[] }> {
    validateFolderPath(folder);
    labelsToAdd = labelsToAdd.map(toLabelPath);
    labelsToRemove = labelsToRemove.map(toLabelPath);
    for (const l of [...labelsToAdd, ...labelsToRemove]) validateFolderPath(l);
    this.log(`[IMAP] Updating labels for UID ${uid} in ${folder} (+${labelsToAdd.length}, -${labelsToRemove.length})`);

    const client = this.createClient();
    try {
      await client.connect();

      // Resolve Message-ID up front — removals need it to find the message in
      // each label mailbox (per-mailbox UIDs differ from the source). UID
      // check before label pre-check so a wrong UID surfaces ahead of label
      // errors (matches the update_message_flags / move_message pattern).
      let messageId = "";
      const sourceLock = await this.lockFolder(client, folder);
      try {
        const msg = await client.fetchOne(String(uid), { uid: true, envelope: true }, { uid: true });
        if (!msg) throw new Error(`Message UID ${uid} not found in ${folder}`);
        messageId = msg.envelope?.messageId ?? "";

        // Pre-check that each label-to-add EXISTS before we COPY. status()
        // throws with mailboxMissing when the label isn't a mailbox; we
        // translate to "Label not found". Required because imapflow's
        // messageCopy returns `false` (rather than throws) for missing
        // destinations, and Proton Mail Bridge returns a bare "Command
        // failed" without `mailboxMissing` — both would silently swallow.
        labelsToAdd = await this.existingLabels(client, labelsToAdd);

        for (const label of labelsToAdd) {
          const result = await client.messageCopy(String(uid), label, { uid: true });
          if (result === false) {
            // Pre-check confirmed the mailbox existed; a falsy result here is
            // a genuine COPY failure (e.g. permissions, quota), not "missing".
            throw new Error(`Failed to copy UID ${uid} to ${label}`);
          }
        }
      } finally {
        sourceLock.release();
      }

      if (labelsToRemove.length > 0 && !messageId) {
        throw new Error(`Cannot remove labels — message UID ${uid} in ${folder} has no Message-ID header`);
      }

      const removed: string[] = [];
      const notApplied: string[] = [];
      for (const label of labelsToRemove) {
        let labelLock;
        try {
          labelLock = await this.lockFolder(client, label);
        } catch (err) {
          // Label doesn't exist as a mailbox → the message can't carry it → no-op.
          if (err instanceof Error && /^Folder not found:/.test(err.message)) {
            notApplied.push(label);
            continue;
          }
          throw err;
        }
        try {
          const matches = await client.search({ header: { "Message-ID": messageId } }, { uid: true });
          if (!matches || matches.length === 0) {
            notApplied.push(label);
            continue;
          }
          await client.messageDelete(matches.join(","), { uid: true });
          removed.push(label);
        } finally {
          labelLock.release();
        }
      }

      return { added: [...labelsToAdd], removed, notApplied };
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Return attachment metadata for a message without downloading the body.
   */
  async listAttachments(folder: string, uid: number): Promise<AttachmentMeta[]> {
    validateFolderPath(folder);
    this.log(`[IMAP] Listing attachments for UID ${uid} in ${folder}`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        const msg = await client.fetchOne(String(uid), { uid: true, bodyStructure: true }, { uid: true });
        if (!msg) {
          throw new Error(`Message UID ${uid} not found in ${folder}`);
        }
        return msg.bodyStructure ? ImapService.extractAttachments(msg.bodyStructure) : [];
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Mark all unread messages in a folder as read.
   * Optionally limit to messages older than a given date.
   * Returns the number of messages marked.
   */
  async markAllRead(folder: string, olderThan?: string, options: { dryRun?: boolean } = {}): Promise<number> {
    validateFolderPath(folder);
    const previewSuffix = options.dryRun ? " (dry-run)" : "";
    this.log(
      `[IMAP] Marking all unread as read in ${folder}${olderThan ? ` before ${olderThan}` : ""}${previewSuffix}`,
    );
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        const query: SearchObject = { seen: false };
        if (olderThan) query.before = shiftDate(olderThan, 1);

        const found = (await client.search(query, { uid: true })) || [];
        const inRange = utcDateFilter(undefined, olderThan);
        const result = inRange ? await this.keepByInternalDate(client, found, inRange) : found;
        if (!result || result.length === 0) {
          // Same guard as list/search: "Labels" isn't a mailbox with nothing unread.
          await this.assertSelectableFolder(folder);
          return 0;
        }

        if (options.dryRun) return result.length;

        await client.messageFlagsAdd(uidSet(result), ["\\Seen"], { uid: true });
        return result.length;
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Find a message by its Message-ID header. Returns the UID if found.
   */
  async findByMessageId(folder: string, messageId: string): Promise<number | undefined> {
    validateFolderPath(folder);
    this.log(`[IMAP] Searching for Message-ID ${messageId} in ${folder}`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        const result = await client.search({ header: { "Message-ID": messageId } }, { uid: true });
        if (!result || result.length === 0) return undefined;
        return result[result.length - 1]; // Return the last (most recent) match
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Look up the Sent-folder copy of a just-sent message with a short retry loop
   * (Proton's SEARCH index can lag a fresh APPEND by a few seconds), and, when
   * found, also FETCH its Reply-To header so callers can detect server-side
   * rewriting (Proton SMTP overrides Reply-To values not matching an
   * authenticated identity).
   *
   * The Sent folder path is resolved via the IMAP `\Sent` special-use annotation,
   * falling back to the literal "Sent" name if no annotation is published.
   *
   * Returns `uid: undefined` when the lookup didn't converge — the caller should
   * surface that as a best-effort miss, not an error.
   */
  /**
   * Sent-copy lookup schedules (waits between attempts). SMTP accepting the
   * message is the success condition; the lookup only confirms it. "quick"
   * (the default) gives up after ~5 s so a send doesn't hold the tool call for
   * the ~30 s Proton can take to file the copy (Mate run 2026-11-29: most of
   * every send was this wait); "wait" keeps the full ~30 s window.
   *
   * Live probe (2026-11-29, 3 self-sends): the copy appeared in Sent 14-25 s
   * after SMTP accepted it, at the same moment on a held connection, after a
   * NOOP and on a fresh connection, so the view isn't stale; Proton is just
   * slow to file it. The old growing backoff (checks at 12.7, 20.2, 30.2 s)
   * then found a copy up to 10 s late, which is why so many sends reported
   * ~31 s. "wait" now checks every 2 s.
   */
  static readonly SENT_LOOKUP = {
    quick: [500, 1000, 1500, 2000],
    wait: Array.from({ length: 15 }, () => 2000),
  } as const;

  async findSentCopyMeta(
    messageId: string,
    options: { budget?: "quick" | "wait"; retries?: number; backoffMs?: number[] } = {},
  ): Promise<{ uid?: number; folder: string; replyTo?: string }> {
    // Default to 8 attempts with 7 waits totaling ~30s — Proton Bridge SEARCH
    // lag occasionally exceeded the prior ~17s window under burst conditions,
    // producing non-deterministic verification (back-to-back send_email calls
    // in the same session saw one verified and the next unverified). The wait
    // happens between attempts, so attempts=8 uses backoff[0..6] (the trailing
    // value would fire only if a 9th attempt existed). The loop breaks as soon
    // as the Message-ID resolves, so a fast-converging Sent copy still returns
    // in ~1s — the long tail only kicks in when the bridge actually lags.
    const schedule = ImapService.SENT_LOOKUP[options.budget ?? "quick"];
    const backoff = options.backoffMs ?? [...schedule];
    const retries = options.retries ?? backoff.length + 1;
    this.log(`[IMAP] Looking up Sent copy for Message-ID ${messageId} (retries=${retries})`);

    const client = this.createClient();
    try {
      await client.connect();
      const folders = await this.specialFolderResolver.resolve(client);
      const folder = folders.sent ?? "Sent";

      let uid: number | undefined;
      const started = Date.now();
      const attemptLog = (attempt: number, path: string, hit: boolean) =>
        this.log(
          `[IMAP] Sent lookup attempt ${attempt + 1}/${retries} at ${((Date.now() - started) / 1000).toFixed(1)} s: ${path} ${hit ? "hit" : "miss"} (EXISTS ${client.mailbox && typeof client.mailbox === "object" ? client.mailbox.exists : "?"})`,
        );
      for (let attempt = 0; attempt < retries; attempt++) {
        try {
          const lock = await this.lockFolder(client, folder);
          try {
            const result = await client.search({ header: { "Message-ID": messageId } }, { uid: true });
            attemptLog(attempt, "SEARCH", !!result && result.length > 0);
            if (result && result.length > 0) {
              uid = result[result.length - 1];
              break;
            }
            // SEARCH reads Bridge's index, which can lag the mailbox itself
            // (QA 2026-11-25 B9: a large forward was in Sent but reported
            // unverified). A just-sent copy is among the last messages added
            // to Sent, so read their Message-IDs directly.
            uid = await this.findAmongRecent(client, messageId, 20);
            attemptLog(attempt, "recent-scan", uid !== undefined);
            if (uid !== undefined) break;
          } finally {
            lock.release();
          }
        } catch (err) {
          if (!isMailboxMissingError(err)) throw err;
        }
        if (attempt < retries - 1) {
          await new Promise((r) => setTimeout(r, backoff[Math.min(attempt, backoff.length - 1)]));
        }
      }

      if (uid === undefined) return { folder };

      // Found — also read the delivered Reply-To header so callers can detect rewriting.
      let replyTo: string | undefined;
      try {
        const lock = await this.lockFolder(client, folder);
        try {
          const msg = await client.fetchOne(
            String(uid),
            { uid: true, envelope: true, headers: ["reply-to", "bcc"] },
            { uid: true },
          );
          const headersStr = msg && msg.headers ? msg.headers.toString("utf-8") : "";
          const match = headersStr.match(/^Reply-To:\s*(.+(?:\r?\n[ \t]+.+)*)/im);
          if (match) replyTo = match[1].replace(/\r?\n[ \t]+/g, " ").trim();
          // Your own sent mail is read; Proton leaves the Sent copy unread,
          // which piled up unread counts and "Still unread" hints (QA
          // 2026-11-27). Best-effort. Not when the account is a recipient:
          // Proton keeps one message for the Sent and INBOX copies, so this
          // would mark the arrival read too (QA 2026-11-30).
          if (!this.addressedToSelf(msg || undefined, headersStr)) {
            await client.messageFlagsAdd(String(uid), ["\\Seen"], { uid: true }).catch(() => {});
          }
        } finally {
          lock.release();
        }
      } catch {
        // Reply-To inspection is best-effort; don't fail the whole lookup.
      }

      return { uid, folder, replyTo };
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /** Whether the account itself is among a sent message's To, Cc or Bcc (`+tag` included). */
  private addressedToSelf(msg: FetchMessageObject | undefined, headers: string): boolean {
    const self = this.config.auth.user;
    if (!self) return false;
    const listed = [...(msg?.envelope?.to ?? []), ...(msg?.envelope?.cc ?? []), ...(msg?.envelope?.bcc ?? [])]
      .map((a) => a.address ?? "")
      .filter(Boolean);
    const bcc = /^Bcc:\s*(.+(?:\r?\n[ \t]+.+)*)/im.exec(headers)?.[1] ?? "";
    for (const m of bcc.matchAll(/[^\s<>,;"]+@[^\s<>,;"]+/g)) listed.push(m[0]);
    return listed.some((a) => isSelfAddress(a, self));
  }

  /**
   * UID of the message with this Message-ID among the last `count` messages
   * added to the selected mailbox (by sequence number, i.e. order added —
   * right for "did my APPEND/send land", unlike "newest by date").
   */
  private async findAmongRecent(client: ImapFlow, messageId: string, count: number): Promise<number | undefined> {
    const exists = client.mailbox && typeof client.mailbox === "object" ? client.mailbox.exists : 0;
    if (!exists) return undefined;
    const want = messageId.replace(/^<|>$/g, "").toLowerCase();
    let found: number | undefined;
    for await (const msg of client.fetch(`${Math.max(1, exists - count + 1)}:*`, { uid: true, envelope: true })) {
      if ((msg.envelope?.messageId ?? "").replace(/^<|>$/g, "").toLowerCase() === want) found = msg.uid;
    }
    return found;
  }

  /**
   * Get all messages in a conversation thread by walking References and In-Reply-To headers.
   * Searches within a single folder. Use `getThreadByMessageId` for cross-folder threads.
   */
  async getThread(folder: string, uid: number, limit: number): Promise<MessageSummary[]> {
    validateFolderPath(folder);
    this.log(`[IMAP] Getting thread for UID ${uid} in ${folder}`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        const seed = await this.fetchThreadSeed(client, uid, folder);
        const knownIds = this.collectSeedIds(seed);
        const allUids = new Set<number>([uid]);
        await this.walkReferences(client, knownIds, allUids, limit);
        return await this.fetchThreadEnvelopes(client, allUids, limit);
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Walk a conversation thread by Message-ID across the default folder set
   * (INBOX + Sent + All Mail). Avoids the UID-collision footgun of `getThread`:
   * Message-IDs are globally unique, UIDs are per-folder.
   *
   * Missing folders (e.g. "All Mail" on providers that don't ship it) are skipped.
   * Returns messages tagged with their source folder so the caller can navigate back.
   */
  async getThreadByMessageId(
    messageId: string,
    limit: number,
    folders: readonly string[] = DEFAULT_THREAD_FOLDERS,
  ): Promise<ThreadMember[]> {
    for (const folder of folders) validateFolderPath(folder);
    this.log(`[IMAP] Getting thread by Message-ID ${messageId} across ${folders.join(", ")}`);
    const client = this.createClient();
    let threadRows: ThreadMember[] = [];
    try {
      await client.connect();

      // Step 1: locate the seed message by Message-ID. Walk folders until found.
      let seedFolder: string | undefined;
      let seedUid: number | undefined;
      for (const folder of folders) {
        let lock;
        try {
          lock = await client.getMailboxLock(folder);
        } catch (err) {
          if (isMailboxMissingError(err)) continue;
          throw err;
        }
        try {
          const found = await client.search({ header: { "Message-ID": messageId } }, { uid: true });
          if (found && found.length > 0) {
            seedFolder = folder;
            seedUid = found[found.length - 1];
            break;
          }
        } finally {
          lock.release();
        }
      }

      if (seedFolder === undefined || seedUid === undefined) {
        throw new Error(`Message with Message-ID ${messageId} not found in ${folders.join(", ")}`);
      }

      // Step 2: fetch the seed headers to find related Message-IDs.
      const seedLock = await this.lockFolder(client, seedFolder);
      let knownIds: Set<string>;
      try {
        const seed = await this.fetchThreadSeed(client, seedUid, seedFolder);
        knownIds = this.collectSeedIds(seed);
      } finally {
        seedLock.release();
      }

      // Step 3: walk each folder collecting UIDs that match any known Message-ID.
      const perFolder = new Map<string, Set<number>>();
      for (const folder of folders) {
        let lock;
        try {
          lock = await client.getMailboxLock(folder);
        } catch (err) {
          if (isMailboxMissingError(err)) continue;
          throw err;
        }
        try {
          const uids = new Set<number>();
          if (folder === seedFolder) uids.add(seedUid);
          await this.walkReferences(client, knownIds, uids, limit);
          if (uids.size > 0) perFolder.set(folder, uids);
        } finally {
          lock.release();
        }
      }

      // Step 4: fetch envelopes per-folder and merge.
      const merged: ThreadMember[] = [];
      for (const [folder, uids] of perFolder.entries()) {
        const lock = await this.lockFolder(client, folder);
        try {
          const envelopes = await this.fetchThreadEnvelopes(client, uids, limit);
          for (const env of envelopes) merged.push({ ...env, folder });
        } finally {
          lock.release();
        }
      }

      // De-duplicate by Message-ID: under Proton's label model, one physical
      // message can appear in multiple mailboxes (INBOX + All Mail, etc.), each
      // with its own UID. The headline thread count should reflect distinct
      // messages, not mailbox copies. Prefer the non-"All Mail" copy as the
      // canonical row; surface the alternate folders via mailboxCopies/otherFolders
      // so the caller still sees the cross-namespace state.
      const { deduped, noMsgId } = ImapService.mergeThreadCopies(merged, seedFolder);
      const result = [...deduped, ...noMsgId];
      result.sort((a, b) => {
        const da = a.date ? new Date(a.date).getTime() : 0;
        const db = b.date ? new Date(b.date).getTime() : 0;
        return da !== db ? da - db : a.uid - b.uid;
      });
      threadRows = result.slice(0, limit);
    } finally {
      await client.logout().catch(() => {});
    }
    // Rewrite any All Mail-only members to their real storage folder + UID. The
    // default walk (INBOX + Sent + All Mail) misses threads stored in a user
    // folder (e.g. Folders/X) — those surface only via the All Mail virtual copy,
    // pairing the row with an All Mail UID that is invalid in any real folder. An
    // agent copying that UID into a single-folder tool (move_message /
    // delete_message) would then target the wrong message or no-op. Reuses the
    // same reroute the thread-mutation ops use; it opens a short-lived connection
    // only when orphans are actually present, and is a no-op otherwise.
    return await this.rerouteAllMailOrphans(threadRows);
  }

  /**
   * Collapse mailbox copies of the same message (same Message-ID) into one
   * row per message. The row keeps the copy that stands for the message —
   * the seed's folder, then INBOX, then another real folder, then All Mail —
   * and lists every other copy with its folder and UID, once each. (Lowest
   * UID used to decide, which made a self-sent thread's Sent copies stand in
   * for its INBOX ones and dropped the other copies' UIDs.)
   */
  static mergeThreadCopies(
    rows: ThreadMember[],
    seedFolder: string,
  ): { deduped: ThreadMember[]; noMsgId: ThreadMember[] } {
    const byMsgId = new Map<string, ThreadMember[]>();
    const noMsgId: ThreadMember[] = [];
    for (const row of rows) {
      // One Proton message = one X-Pm-Internal-Id. Alias deliveries share a
      // Message-ID but are separate messages (QA 2026-11-26), so the
      // Message-ID is only the fallback key, for servers without the header.
      const key = row.internalId ?? row.messageId;
      if (!key) {
        noMsgId.push(row);
        continue;
      }
      const list = byMsgId.get(key) ?? [];
      list.push(row);
      byMsgId.set(key, list);
    }
    // Views last, even when the seed was found through one: a real folder's
    // UID is the one every tool can act on (QA 2026-11-30 Pace).
    const rank = (folder: string) =>
      isAggregateView(folder) ? 3 : folder === seedFolder ? 0 : folder.toUpperCase() === "INBOX" ? 1 : 2;
    const deduped: ThreadMember[] = [];
    for (const group of byMsgId.values()) {
      group.sort((a, b) => rank(a.folder) - rank(b.folder) || a.uid - b.uid);
      const [primary, ...rest] = group;
      const seen = new Set<string>([`${primary.folder}#${primary.uid}`]);
      const copies: MailboxCopy[] = [];
      for (const r of rest) {
        const key = `${r.folder}#${r.uid}`;
        if (seen.has(key)) continue;
        seen.add(key);
        copies.push({ folder: r.folder, uid: r.uid });
      }
      deduped.push({
        ...primary,
        mailboxCopies: copies.length + 1,
        copies,
        otherFolders: [...new Set(copies.map((c) => c.folder))],
      });
    }
    return { deduped, noMsgId };
  }

  private async fetchThreadSeed(client: ImapFlow, uid: number, folder: string): Promise<FetchMessageObject> {
    const seed = await client.fetchOne(
      String(uid),
      { uid: true, envelope: true, headers: ["references"] },
      { uid: true },
    );
    if (!seed) throw new Error(`Message UID ${uid} not found in ${folder}`);
    if (!seed.envelope?.messageId) throw new Error(`Message UID ${uid} has no Message-ID`);
    return seed;
  }

  private collectSeedIds(seed: FetchMessageObject): Set<string> {
    const ids = new Set<string>();
    if (seed.envelope?.messageId) ids.add(seed.envelope.messageId);
    const headersStr = seed.headers ? seed.headers.toString("utf-8") : "";
    const referencesMatch = headersStr.match(/^References:\s*(.+(?:\r?\n[ \t]+.+)*)/im);
    const referencesRaw = referencesMatch ? referencesMatch[1].replace(/\r?\n[ \t]+/g, " ") : "";
    const refMatches = referencesRaw.match(/<[^>]+>/g);
    if (refMatches) for (const ref of refMatches) ids.add(ref);
    if (seed.envelope?.inReplyTo) ids.add(seed.envelope.inReplyTo);
    return ids;
  }

  private async walkReferences(
    client: ImapFlow,
    knownIds: Set<string>,
    collected: Set<number>,
    limit: number,
  ): Promise<void> {
    for (const msgId of knownIds) {
      const byId = await client.search({ header: { "Message-ID": msgId } }, { uid: true });
      if (byId && byId.length > 0) for (const u of byId) collected.add(u);
      const byRef = await client.search({ header: { References: msgId } }, { uid: true });
      if (byRef && byRef.length > 0) for (const u of byRef) collected.add(u);
      const byReply = await client.search({ header: { "In-Reply-To": msgId } }, { uid: true });
      if (byReply && byReply.length > 0) for (const u of byReply) collected.add(u);
      if (collected.size >= limit) break;
    }
  }

  private async fetchThreadEnvelopes(client: ImapFlow, uids: Set<number>, limit: number): Promise<MessageSummary[]> {
    if (uids.size === 0) return [];
    const uidList = [...uids].slice(0, limit);
    const fetchRange = uidList.join(",");
    const messages: MessageSummary[] = [];
    for await (const msg of client.fetch(
      fetchRange,
      { uid: true, envelope: true, flags: true, headers: ["x-pm-internal-id"] },
      { uid: true },
    )) {
      const summary = this.toSummary(msg);
      const id = parseInternalId(msg.headers);
      if (id) summary.internalId = id;
      messages.push(summary);
    }
    messages.sort((a, b) => {
      const da = a.date ? new Date(a.date).getTime() : 0;
      const db = b.date ? new Date(b.date).getTime() : 0;
      return da !== db ? da - db : a.uid - b.uid;
    });
    return messages;
  }

  /**
   * Move multiple messages to a destination folder in one IMAP operation.
   * Pre-checks existence via FETCH (see existingUidSet) to identify phantom UIDs
   * before issuing messageMove.
   */
  async bulkMove(folder: string, uids: number[], destination: string): Promise<BulkMoveResult> {
    validateFolderPath(folder);
    if (isAggregateView(folder)) {
      throw new Error(
        `"${folder}" only shows messages stored in other folders, and Bridge doesn't allow moving or deleting from it directly. bulk_move / bulk_delete and move_message / delete_message handle ${folder} UIDs by acting on each message's real folder (or filing it if it has none).`,
      );
    }
    validateFolderPath(destination);
    assertMoveDestination(folder, destination);
    this.log(`[IMAP] Bulk-moving ${uids.length} UIDs from ${folder} to ${destination}`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        const existingSet = await this.existingUidSet(client, uids);
        const notFound = uids.filter((u) => !existingSet.has(u));
        const toMove = uids.filter((u) => existingSet.has(u));

        if (toMove.length === 0) {
          return { moved: 0, notFound, newUids: [], destination };
        }

        let result = await client.messageMove(toMove.join(","), destination, { uid: true });
        if (result === false) {
          let missing = false;
          try {
            await client.status(destination, { messages: true });
          } catch (err) {
            missing = isMailboxMissingError(err);
          }
          if (missing) {
            ({ result, destination } = await this.moveIntoResolvedDestination(
              client,
              folder,
              toMove.join(","),
              destination,
            ));
          }
          // Refused (e.g. out of All Mail): these UIDs exist, so they failed
          // rather than went missing (QA 2026-11-26 reported them "notFound").
          if (result === false) return { moved: 0, notFound, failed: toMove, newUids: [], destination };
        }

        const newUids = toMove.map((u) => result.uidMap?.get(u)).filter((v): v is number => typeof v === "number");
        return { moved: toMove.length, notFound, newUids, destination };
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Delete multiple messages in one IMAP operation.
   * When permanent=false, moves to the resolved Trash folder (soft-delete).
   * When permanent=true, expunges via messageDelete.
   */
  /**
   * Delete messages for good, the only way Proton does it: move them to
   * Trash, then expunge them there.
   *
   * Expunging in any other folder only removes that folder's label: the
   * message survives in All Mail and its labels, in no folder at all (QA
   * 2026-11-26 bug 1, where "permanently deleted" mail stayed readable).
   * This moves exactly the given UIDs, takes their Trash UIDs from the
   * move's UID map, expunges exactly those, and verifies they are gone. It
   * never falls back to a plain EXPUNGE in Trash, which would also remove
   * every other message there marked \Deleted.
   */
  async permanentlyDelete(folder: string, uids: number[]): Promise<PermanentDeleteResult> {
    validateFolderPath(folder);
    if (isAggregateView(folder)) {
      throw new Error(
        `"${folder}" only shows messages stored in other folders, so messages can't be deleted from it. Find the message in its real folder (e.g. with search_messages there) and delete it from there.`,
      );
    }
    const trash = (await this.getSpecialFolders()).trash ?? "Trash";
    this.log(`[IMAP] Permanently deleting ${uids.length} UIDs from ${folder} via ${trash}`);
    const client = this.createClient();
    try {
      await client.connect();
      if (!client.capabilities?.has("UIDPLUS")) {
        throw new Error(
          "The server doesn't support UIDPLUS, so messages can't be deleted one by one without risking others in Trash. Nothing was deleted.",
        );
      }
      const inTrash = folder === trash || folder.toLowerCase() === "trash";
      let notFound: number[] = [];
      const failed: number[] = [];
      // Source UID -> UID in Trash.
      const trashUid = new Map<number, number>();

      const lock = await this.lockFolder(client, folder);
      try {
        const existing = await this.existingUidSet(client, uids);
        notFound = uids.filter((u) => !existing.has(u));
        const present = uids.filter((u) => existing.has(u));
        if (inTrash) {
          for (const u of present) trashUid.set(u, u);
        } else if (present.length > 0) {
          const moved = await client.messageMove(uidSet(present), trash, { uid: true });
          if (moved === false) {
            failed.push(...present);
          } else {
            for (const u of present) {
              const t = moved.uidMap?.get(u);
              if (t === undefined) failed.push(u);
              else trashUid.set(u, t);
            }
          }
        }
      } finally {
        lock.release();
      }

      if (trashUid.size > 0) {
        const trashLock = await this.lockFolder(client, trash);
        try {
          const targets = [...trashUid.values()];
          await client.messageDelete(uidSet(targets), { uid: true });
          const left = await this.existingUidSet(client, targets);
          for (const [source, t] of trashUid) if (left.has(t)) failed.push(source);
        } finally {
          trashLock.release();
        }
      }
      return { deleted: trashUid.size - failed.filter((u) => trashUid.has(u)).length, notFound, failed, trash };
    } finally {
      await client.logout().catch(() => {});
    }
  }

  async bulkDelete(folder: string, uids: number[], permanent: boolean): Promise<BulkDeleteResult> {
    validateFolderPath(folder);
    this.log(`[IMAP] Bulk-deleting ${uids.length} UIDs from ${folder} (permanent=${permanent})`);

    if (!permanent) {
      const special = await this.getSpecialFolders();
      const trashFolder = special.trash ?? "Trash";
      const move = await this.bulkMove(folder, uids, trashFolder);
      return {
        deleted: move.moved,
        notFound: move.notFound,
        failed: move.failed,
        newUids: move.newUids,
        destination: move.destination,
      };
    }

    const result = await this.permanentlyDelete(folder, uids);
    return { deleted: result.deleted, notFound: result.notFound, failed: result.failed, destination: result.trash };
  }

  /**
   * Add and/or remove flags on multiple messages in one IMAP operation.
   * Pre-checks existence via FETCH (see existingUidSet) to identify phantom UIDs
   * without being misled by SEARCH index lag.
   */
  async bulkUpdateFlags(
    folder: string,
    uids: number[],
    flagsToAdd: string[],
    flagsToRemove: string[],
  ): Promise<BulkFlagResult> {
    validateFolderPath(folder);
    assertNoFlagOverlap(flagsToAdd, flagsToRemove);
    this.log(`[IMAP] Bulk flag update on ${uids.length} UIDs in ${folder}`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        const existingSet = await this.existingUidSet(client, uids);
        const notFound = uids.filter((u) => !existingSet.has(u));
        const toUpdate = uids.filter((u) => existingSet.has(u));

        if (toUpdate.length === 0) {
          return { affected: 0, notFound, notApplied: [] };
        }

        const range = toUpdate.join(",");
        if (flagsToAdd.length > 0) {
          await client.messageFlagsAdd(range, flagsToAdd, { uid: true });
        }
        if (flagsToRemove.length > 0) {
          await client.messageFlagsRemove(range, flagsToRemove, { uid: true });
        }

        // Post-STORE verify: re-fetch flags and compute the silently-dropped set.
        // A flag is reported notApplied if the server failed to apply (or
        // remove) it on *every* affected UID — the common Proton case is a
        // user keyword that's universally dropped. Per-UID partial outcomes
        // would surface as `affected` < `toUpdate.length`, which v1.0 does not
        // try to model.
        const flagsByUid = new Map<number, Set<string>>();
        for await (const m of client.fetch(range, { uid: true, flags: true }, { uid: true })) {
          flagsByUid.set(m.uid, new Set(m.flags ? [...m.flags] : []));
        }
        const notApplied: string[] = [];
        // Per UID, so a change that didn't stick on some messages is visible
        // too, not only one that failed on all of them (QA 2026-11-27).
        const missedUids = new Set<number>();
        for (const f of flagsToAdd) {
          const missed = [...flagsByUid].filter(([, s]) => !s.has(f)).map(([u]) => u);
          if (missed.length === flagsByUid.size && missed.length > 0) notApplied.push(f);
          missed.forEach((u) => missedUids.add(u));
        }
        for (const f of flagsToRemove) {
          const missed = [...flagsByUid].filter(([, s]) => s.has(f)).map(([u]) => u);
          if (missed.length === flagsByUid.size && missed.length > 0) notApplied.push(f);
          missed.forEach((u) => missedUids.add(u));
        }
        return {
          affected: toUpdate.length,
          uids: toUpdate,
          notFound,
          notApplied,
          notAppliedUids: [...missedUids].sort((a, b) => a - b),
        };
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Add and/or remove Proton labels on many messages in one connection.
   *
   * Adds are batched: one IMAP COPY of the joined UID range per label. Removes
   * are per-Message-ID lookups inside the label mailbox — labels carry their
   * own per-mailbox UIDs that differ from the source UIDs, so we must locate
   * each via the source's Message-ID header.
   *
   * `notApplied` aggregates labels whose operation was a no-op across the whole
   * batch (e.g. a remove for a label none of the affected UIDs actually
   * carried, or a remove targeting a label that doesn't exist as a mailbox).
   */
  async bulkUpdateLabels(
    folder: string,
    uids: number[],
    labelsToAdd: string[],
    labelsToRemove: string[],
  ): Promise<BulkLabelResult> {
    validateFolderPath(folder);
    labelsToAdd = labelsToAdd.map(toLabelPath);
    labelsToRemove = labelsToRemove.map(toLabelPath);
    for (const l of [...labelsToAdd, ...labelsToRemove]) validateFolderPath(l);
    this.log(`[IMAP] Bulk label update on ${uids.length} UIDs in ${folder}`);

    const client = this.createClient();
    try {
      await client.connect();

      // Lock the source folder BEFORE the existence pre-check — `existingUidSet`
      // runs an IMAP FETCH, which requires a selected mailbox. Without the
      // lock, FETCH operates on whatever mailbox imapflow happened to have
      // selected (or none), so every UID would be reported as `notFound` while
      // the subsequent COPY still succeeded — making bulk_update_labels report
      // "0 message(s) updated" even though the label was applied.
      const messageIds = new Map<number, string>();
      let notFound: number[] = [];
      let toUpdate: number[] = [];
      const sourceLock = await this.lockFolder(client, folder);
      try {
        const existingSet = await this.existingUidSet(client, uids);
        notFound = uids.filter((u) => !existingSet.has(u));
        toUpdate = uids.filter((u) => existingSet.has(u));

        if (toUpdate.length === 0) {
          return { affected: 0, notFound, notApplied: [] };
        }

        // Fetch Message-IDs for the affected UIDs in the source folder — required
        // for the remove path.
        for await (const m of client.fetch(toUpdate.join(","), { uid: true, envelope: true }, { uid: true })) {
          if (m.envelope?.messageId) messageIds.set(m.uid, m.envelope.messageId);
        }

        // ADD path: status() pre-check per label, then one COPY of the range.
        labelsToAdd = await this.existingLabels(client, labelsToAdd);
        for (const label of labelsToAdd) {
          const result = await client.messageCopy(toUpdate.join(","), label, { uid: true });
          if (result === false) {
            throw new Error(`Failed to copy ${toUpdate.length} UID(s) to ${label}`);
          }
        }
      } finally {
        sourceLock.release();
      }

      // REMOVE path: per-label, walk the label mailbox and DELETE matches.
      const notApplied: string[] = [];
      for (const label of labelsToRemove) {
        let labelLock;
        try {
          labelLock = await this.lockFolder(client, label);
        } catch (err) {
          if (err instanceof Error && /^Folder not found:/.test(err.message)) {
            notApplied.push(label);
            continue;
          }
          throw err;
        }
        try {
          const toDelete: number[] = [];
          for (const mid of messageIds.values()) {
            const matches = await client.search({ header: { "Message-ID": mid } }, { uid: true });
            if (matches && matches.length > 0) toDelete.push(...matches);
          }
          if (toDelete.length === 0) {
            notApplied.push(label);
            continue;
          }
          await client.messageDelete(toDelete.join(","), { uid: true });
        } finally {
          labelLock.release();
        }
      }

      return { affected: toUpdate.length, uids: toUpdate, notFound, notApplied };
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Save a raw RFC 5322 message to a folder (IMAP APPEND).
   * Returns the UID of the appended message if the server supports UIDPLUS.
   */
  async saveDraft(folder: string, rawMessage: Buffer): Promise<{ uid?: number }> {
    validateFolderPath(folder);
    this.log(`[IMAP] Saving draft to ${folder}`);
    const client = this.createClient();
    try {
      await client.connect();
      let result;
      try {
        result = await client.append(folder, rawMessage, ["\\Draft", "\\Seen"]);
      } catch (err) {
        if (isMailboxMissingError(err)) {
          throw new Error(`Folder not found: ${folder}`);
        }
        throw err;
      }
      if (result === false) {
        throw new Error(`Failed to save draft to ${folder}`);
      }
      return { uid: result.uid };
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Raw mailbox-create call shared by `createFolder` and `createLabel`. Has no
   * namespace policy — both wrappers apply their own front-side guards. Translates
   * already-exists into idempotent success (covers both the `ALREADYEXISTS` code
   * path and Proton Mail Bridge's bare "Command failed" via a status() probe).
   *
   * `friendlyKind` controls the surfaced wording in the namespace-hint fallback
   * ("folder" vs "label") for unprefixed paths that Proton refuses outright.
   */
  /**
   * The mailbox's path as the server spells it. Bridge matches names
   * case-insensitively when creating, but label and move paths must match
   * exactly, so "already exists" must report the existing spelling.
   */
  private static async listedPath(client: ImapFlow, path: string): Promise<string> {
    try {
      const listed = await client.list();
      const hit = Array.isArray(listed)
        ? listed.find((mb) => (mb.path ?? "").toLowerCase() === path.toLowerCase())
        : undefined;
      return hit?.path ?? path;
    } catch {
      return path;
    }
  }

  private async createMailboxRaw(
    path: string,
    friendlyKind: "folder" | "label",
  ): Promise<{ created: boolean; alreadyExists?: boolean; path: string }> {
    this.log(`[IMAP] Creating ${friendlyKind} ${path}`);
    const client = this.createClient();
    try {
      await client.connect();
      try {
        await client.mailboxCreate(path);
        return { created: true, path };
      } catch (err) {
        const e = err as Error & { serverResponseCode?: string };
        if (e.serverResponseCode === "ALREADYEXISTS" || /already exists/i.test(e.message)) {
          return { created: false, alreadyExists: true, path: await ImapService.listedPath(client, path) };
        }
        try {
          await client.status(path, { messages: true });
          return { created: false, alreadyExists: true, path: await ImapService.listedPath(client, path) };
        } catch {
          // Probe failed — the mailbox really doesn't exist; the create
          // genuinely failed (not an idempotent already-exists).
        }
        // The create genuinely failed with a bare "Command failed" (no
        // actionable code). Consult the live mailbox list to disambiguate the
        // real cause at runtime rather than asserting an unverifiable Proton
        // rule. One extra round-trip on the error path is cheap.
        let existing: Array<{ path?: string }> = [];
        try {
          const listed = await client.list();
          if (Array.isArray(listed)) existing = listed;
        } catch {
          // list() unavailable — fall through to the generic message.
        }
        const leaf = (path.split("/").pop() ?? path).toLowerCase();

        // (1) The exact path already exists but the status() probe didn't see it
        //     (STATUS can behave differently on Proton label-backed mailboxes) —
        //     treat as idempotent success, matching the create* contract.
        const sameName = existing.find((mb) => (mb.path ?? "").toLowerCase() === path.toLowerCase());
        if (sameName) {
          return { created: false, alreadyExists: true, path: sameName.path ?? path };
        }

        if (!/^(Folders|Labels)\//i.test(path)) {
          const hint = friendlyKind === "label" ? "Labels/" : "Folders/";
          throw new Error(
            `Failed to create ${friendlyKind} "${path}". On Proton Mail, ${friendlyKind}s must be created under the "${hint}" namespace (e.g. "${hint}${path}"). Underlying error: ${e.message}`,
          );
        }

        // (2) A different mailbox already owns this leaf name. Proton enforces
        //     unique names across folders and labels, so a label/folder can't
        //     reuse a name held by another mailbox (e.g. the system "Archive"
        //     folder) — and reports the conflict only as a bare "Command
        //     failed". This is evidence-based: we only claim a collision when
        //     the list actually shows one, and it correctly covers the case an
        //     agent hit (Labels/Important/Test succeed, Labels/Archive fails).
        const collision = existing.find((mb) => (mb.path?.split("/").pop() ?? "").toLowerCase() === leaf);
        if (collision) {
          throw new Error(
            `Failed to create ${friendlyKind} "${path}": a mailbox named "${path.split("/").pop()}" already exists ("${collision.path}"), and Proton won't let a ${friendlyKind} reuse a name held by another mailbox. Choose a different name.`,
          );
        }

        // (3) No collision found — translate the opaque bridge error into a
        //     generic-but-actionable message instead of the raw passthrough.
        throw new Error(
          `Failed to create ${friendlyKind} "${path}": Proton rejected the request (server said: "${e.message}"). Likely causes: the name collides with a reserved/existing mailbox, contains characters Proton disallows, or a parent segment doesn't exist.`,
        );
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  async createFolder(path: string): Promise<{ created: boolean; alreadyExists?: boolean; path: string }> {
    validateFolderPath(path);
    // Reject `.` and `..` segments at creation time. Previously create_folder
    // accepted them (Proton happily makes a literal `Folders/..` mailbox) but
    // delete_folder refused to clean them up, leaving the user stuck with
    // folders only removable via the Proton web UI. Now both ends apply the
    // same segment guard.
    if (path.split("/").some((seg) => seg === "." || seg === "..")) {
      throw new Error(`Folder path contains invalid segments (got: "${path}").`);
    }
    // create_folder is for the Folders/ namespace. Labels live under Labels/
    // but the create surface for them is the dedicated `create_label` tool,
    // which takes a bare label name and prepends the namespace internally.
    // Routing folder-creation through Labels/ silently muddies tool discovery
    // for agents — refuse and point at the right tool.
    if (/^Labels\//i.test(path)) {
      throw new Error(
        `Use the create_label tool to create Proton labels — it takes a bare name like "Important" and prepends Labels/ internally (got: "${path}").`,
      );
    }
    // Proton folders live under Folders/; a bare name means one there. A
    // system mailbox can't hold subfolders, so "INBOX/Sub" is refused rather
    // than quietly becoming Folders/INBOX/Sub (QA 2026-11-27).
    if (!/^Folders\//i.test(path)) {
      const root = path.split("/")[0];
      if (path.includes("/") && SYSTEM_MAILBOX_NAME.test(root)) {
        throw new Error(
          `Proton Mail can't nest folders under ${root}. Create "Folders/${path.split("/").slice(1).join("/")}" instead.`,
        );
      }
      path = `Folders/${path}`;
    }
    return this.createMailboxRaw(path, "folder");
  }

  /**
   * Create a Proton label from a bare name (e.g. "Important"). Prepends
   * "Labels/" internally and bypasses createFolder's Labels/-rejection guard
   * (which is intended to redirect callers of `create_folder` to *this* tool —
   * we'd circular-loop if we routed through createFolder).
   */
  async createLabel(name: string): Promise<{ created: boolean; alreadyExists?: boolean; path: string }> {
    // Accept the "Labels/X" form the label tools use, as well as "X".
    name = name.trim().replace(/^labels\//i, "");
    if (!name || name.includes("/")) {
      throw new Error(`Label name must be a non-empty bare name without "/" (got: "${name}").`);
    }
    if (name.split("/").some((seg) => seg === "." || seg === "..")) {
      throw new Error(`Label name contains invalid segments (got: "${name}").`);
    }
    const path = `Labels/${name}`;
    validateFolderPath(path);
    return this.createMailboxRaw(path, "label");
  }

  async renameFolder(from: string, to: string): Promise<{ from: string; to: string }> {
    validateFolderPath(from);
    validateFolderPath(to);
    from = await this.namespacedPath(from);
    // A bare new name stays in the source's namespace: "Work" -> Folders/Work.
    // A system mailbox name is refused rather than shadowed under Folders/.
    if (!/^(Folders|Labels)\//i.test(to)) {
      if (/^(inbox|sent|drafts|trash|spam|junk|archive|all mail|starred)$/i.test(to.trim())) {
        throw new Error(
          `rename_folder is restricted to the "Folders/" and "Labels/" namespaces to protect system mailboxes (to: "${to}").`,
        );
      }
      to = `${from.split("/")[0]}/${to}`;
    }
    // Mirror deleteFolder's namespace + segment guards on BOTH ends. Without
    // this, `rename_folder(from: "INBOX", to: "Folders/Hacked")` succeeded —
    // Proton accepts the rename and relocates the contents, leaving INBOX
    // empty (it gets auto-recreated by Proton, but the original UIDs are gone
    // and the rename is not in-tool reversible). delete_folder has had this
    // check since v0.6.0; rename_folder shipped without it. Required because
    // imapflow's mailboxRename doesn't refuse system mailboxes by name, and
    // Proton Mail only refuses some (Sent, Trash) but not INBOX.
    for (const [label, path] of [
      ["from", from],
      ["to", to],
    ] as const) {
      if (!/^(Folders|Labels)\//i.test(path)) {
        throw new Error(
          `rename_folder is restricted to the "Folders/" and "Labels/" namespaces to protect system mailboxes (${label}: "${path}").`,
        );
      }
      if (path.split("/").some((seg) => seg === "." || seg === "..")) {
        throw new Error(`Folder path contains invalid segments (${label}: "${path}").`);
      }
    }
    // Cross-namespace renames (Folders/X → Labels/Y or vice versa) are
    // semantically nonsense on Proton — labels and folders are different
    // primitives (exclusive vs additive). imapflow forwards the request and
    // Proton responds with a bare "Command failed" that leaks through. Catch
    // the mismatch upfront with an actionable error so the caller knows to
    // copy messages explicitly instead.
    const fromNs = from.match(/^(Folders|Labels)\//i)?.[1].toLowerCase();
    const toNs = to.match(/^(Folders|Labels)\//i)?.[1].toLowerCase();
    if (fromNs && toNs && fromNs !== toNs) {
      throw new Error(
        `rename_folder requires the same namespace on both ends; converting between Folder and Label is not supported (got from: "${from}", to: "${to}"). Use bulk_move (for messages) or update_message_labels (to retag) explicitly.`,
      );
    }
    // Proton labels are flat. Bridge answers a nested label target with a bare
    // failure, after creating the missing parent (`Labels/Nested`) as a stray
    // empty label. Refuse before anything is sent.
    if (toNs === "labels" && to.split("/").length > 2) {
      throw new Error(
        `Labels can't be nested on Proton Mail, so "${to}" isn't a valid label name. Use a single name under Labels/ (e.g. "Labels/${to.split("/").slice(1).join(" ")}").`,
      );
    }
    // Bridge answers this with a bare failure (QA 2026-11-30 fx52).
    if (from === to) {
      throw new Error(`"${from}" is already named "${to}"; nothing to rename.`);
    }
    this.log(`[IMAP] Renaming folder ${from} → ${to}`);
    const client = this.createClient();
    try {
      await client.connect();
      try {
        await client.mailboxRename(from, to);
        return { from, to };
      } catch (err) {
        if (isMailboxMissingError(err)) {
          throw new Error(`Folder not found: ${from}`);
        }
        // Proton Mail Bridge returns a bare "Command failed" without the
        // mailboxMissing signal when the source doesn't exist. Probe with
        // status() — mirrors the post-failure probe pattern moveMessage uses.
        // Post-failure (not pre-check) avoids an extra round-trip on success
        // and the TOCTOU window where the source vanishes between checks.
        try {
          await client.status(from, { messages: true });
        } catch (probeErr) {
          if (isMailboxMissingError(probeErr)) {
            throw new Error(`Folder not found: ${from}`);
          }
        }
        // Renaming onto a name that's taken also fails bare. Proton keeps
        // folder and label names unique across both namespaces, so look for
        // the target's name anywhere.
        const leaf = (to.split("/").pop() ?? to).toLowerCase();
        const taken = (await client.list().catch(() => [])).find(
          (mb) => (mb.path ?? "").toLowerCase() === to.toLowerCase() || (mb.name ?? "").toLowerCase() === leaf,
        );
        if (taken && taken.path !== from) {
          throw new Error(
            `Can't rename "${from}" to "${to}": "${taken.path}" already uses that name, and Proton Mail requires folder and label names to be unique.`,
          );
        }
        throw err;
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Delete a folder or label container. Restricted to the "Folders/" and
   * "Labels/" namespaces so system mailboxes (INBOX, Sent, Trash, etc.) cannot
   * be removed by accident.
   *
   * On Proton Mail Bridge this is *not* a destructive message operation:
   * deleting a folder relocates its contents into "All Mail"; deleting a label
   * simply removes the label and leaves the underlying message untouched in
   * its source folder. The risk profile is metadata-only, so we don't require
   * a confirmation flag.
   */
  async deleteFolder(
    path: string,
    options: { dryRun?: boolean; moveContentsTo?: string } = {},
  ): Promise<DeleteFolderResult> {
    validateFolderPath(path);
    path = await this.namespacedPath(path);
    const isLabel = /^Labels\//i.test(path);
    if (!/^(Folders|Labels)\//i.test(path)) {
      throw new Error(
        `delete_folder is restricted to the "Folders/" and "Labels/" namespaces to protect system mailboxes (got: "${path}").`,
      );
    }
    const { dryRun = false } = options;
    let { moveContentsTo } = options;
    if (moveContentsTo !== undefined) {
      if (isLabel) {
        throw new Error(
          "moveContentsTo applies to folders only: deleting a label just removes the label, and its messages stay in their folders.",
        );
      }
      validateFolderPath(moveContentsTo);
      assertFolderDestination(moveContentsTo);
      if (moveContentsTo === path || moveContentsTo.startsWith(path + "/")) {
        throw new Error(`moveContentsTo can't be "${moveContentsTo}": it's being deleted along with "${path}".`);
      }
    }
    // Note: previously delete_folder also rejected `.`/`..` path segments as
    // defense-in-depth. That guard provided no actual security — IMAP treats
    // paths as opaque literal names, so `Folders/../INBOX` is just a different
    // mailbox name, not a parent reference. The check was blocking legitimate
    // cleanup of adversarial paths created by other IMAP clients (or older
    // versions of this MCP). The same guard remains on create/rename, which
    // is where keeping confusable paths out of existence actually matters.
    this.log(`[IMAP] ${dryRun ? "Previewing delete of" : "Deleting"} folder ${path}`);
    const client = this.createClient();
    try {
      await client.connect();
      // Enumerate children before delete so we can surface the cascade in the
      // response. IMAP's DELETE on a parent folder with children is mostly
      // server-defined behavior; Proton Mail Bridge deletes the whole subtree.
      // Callers expecting "I'll delete the top-level one only" deserve to see
      // that they actually deleted N nested folders too.
      const children: string[] = [];
      let listed: string[] | undefined;
      let entries: MailboxEntry[] | undefined;
      try {
        const all = await client.list();
        listed = all.map((mb) => mb.path.toLowerCase());
        entries = all.map((mb) => ({
          path: mb.path,
          specialUse: mb.specialUse,
          noSelect: mb.flags instanceof Set && (mb.flags.has("\\Noselect") || mb.flags.has("\\NonExistent")),
        }));
        for (const mb of all) {
          if (mb.path !== path && mb.path.startsWith(path + "/")) {
            children.push(mb.path);
          }
        }
      } catch {
        // Non-fatal — if LIST fails we'll still attempt the delete; we just
        // can't enumerate the cascade in the response.
      }
      // The destination as the server spells it, checked before anything
      // moves, dry run or live: a missing one used to fail only once there
      // was mail to move, and a dry run never (QA 2026-11-30 fx52).
      if (moveContentsTo !== undefined && entries !== undefined) {
        const res = resolveMailboxName(moveContentsTo, entries, "folder");
        if (!res.path) {
          throw new Error(
            `Destination folder not found: ${moveContentsTo}. Nothing was deleted.${didYouMean(res.suggestions)}`,
          );
        }
        assertFolderDestination(res.path);
        if (res.path === path || res.path.startsWith(path + "/")) {
          throw new Error(`moveContentsTo can't be "${res.path}": it's being deleted along with "${path}".`);
        }
        moveContentsTo = res.path;
      }
      // Count every mailbox in the subtree, not just the parent: QA
      // (2026-11-25, pain point 5) saw "3 messages relocated" when a child
      // held a 4th. STATUS is read-only and doesn't select the mailbox.
      const counts: Array<{ path: string; messages: number }> = [];
      let missing = false;
      for (const mb of [path, ...children]) {
        try {
          const st = await client.status(mb, { messages: true });
          // status() resolves false when the server refuses STATUS.
          if (st && st.messages !== undefined) counts.push({ path: mb, messages: st.messages });
        } catch (err) {
          // Non-fatal: omit this mailbox's count. A missing folder is
          // reported by the delete itself, or below for a dry run.
          if (mb === path && isMailboxMissingError(err)) missing = true;
        }
      }
      // A dry run fails where the live delete would (QA 2026-11-30: it
      // previewed deleting folders that don't exist). Proton's STATUS can
      // fail without saying the mailbox is missing, so LIST decides too.
      if (dryRun && !counts.some((c) => c.path === path)) {
        if (missing || (listed !== undefined && !listed.includes(path.toLowerCase()))) {
          throw new Error(`Folder not found: ${path}`);
        }
      }
      const messageCount = counts.length ? counts.reduce((n, c) => n + c.messages, 0) : undefined;
      if (dryRun) return { path, children, counts, messageCount, isLabel, moved: 0, dryRun: true };

      // Optionally rescue the mail first, so it lands somewhere visible
      // rather than only in All Mail.
      let moved = 0;
      if (moveContentsTo) {
        for (const { path: mb, messages } of counts) {
          if (messages === 0) continue;
          const lock = await this.lockFolder(client, mb);
          try {
            const uids = (await client.search({ all: true }, { uid: true })) || [];
            if (uids.length === 0) continue;
            const result = await client.messageMove(uidSet(uids), moveContentsTo, { uid: true });
            if (result === false) {
              throw new Error(
                `Couldn't move the mail in "${mb}" to "${moveContentsTo}" (does it exist?). Nothing was deleted.`,
              );
            }
            moved += uids.length;
          } finally {
            lock.release();
          }
        }
      }

      try {
        await client.mailboxDelete(path);
      } catch (err) {
        if (isMailboxMissingError(err)) {
          throw new Error(`Folder not found: ${path}`);
        }
        // Proton returns bare "Command failed" without mailboxMissing — probe
        // with status() to disambiguate, mirroring renameFolder.
        try {
          await client.status(path, { messages: true });
        } catch (probeErr) {
          if (isMailboxMissingError(probeErr)) {
            throw new Error(`Folder not found: ${path}`);
          }
        }
        throw err;
      }
      return { path, children, counts, messageCount, isLabel, moved, dryRun: false };
    } finally {
      await client.logout().catch(() => {});
    }
  }

  async emptyFolder(
    folder: string,
    options: { dryRun?: boolean } = {},
  ): Promise<{ expunged: number; failed?: number[] }> {
    validateFolderPath(folder);
    const dryRun = options.dryRun ?? false;
    this.log(`[IMAP] ${dryRun ? "Previewing empty of" : "Emptying"} folder ${folder}`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      let released = false;
      try {
        const uids = (await client.search({ all: true }, { uid: true })) || [];
        if (uids.length === 0) {
          return { expunged: 0 };
        }
        // dryRun reports the count that WOULD be expunged without touching mail.
        if (dryRun) {
          return { expunged: uids.length };
        }
        const trash = (await this.getSpecialFolders()).trash ?? "Trash";
        if (folder !== trash && folder.toLowerCase() !== "trash") {
          // Outside Trash an expunge only removes this folder's label, so go
          // through Trash, as a permanent delete does.
          lock.release();
          released = true;
          const result = await this.permanentlyDelete(folder, uids);
          return { expunged: result.deleted, failed: result.failed };
        }
        await client.messageDelete(uidSet(uids), { uid: true });
        const left = await this.existingUidSet(client, uids);
        return { expunged: uids.length - left.size, failed: [...left] };
      } finally {
        if (!released) lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Count messages matching criteria. Returns the SEARCH result length only;
   * no envelopes are fetched. Note: `hasAttachment` is stripped from criteria
   * because counting via the post-filter would require a full envelope scan,
   * defeating the purpose. Use search_messages for hasAttachment filtering.
   */
  async countMessages(folder: string, criteria: SearchCriteria): Promise<number> {
    validateFolderPath(folder);
    this.log(`[IMAP] Counting messages in ${folder}`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        const result = await this.searchByCriteria(client, { ...criteria, hasAttachment: undefined });
        const count = result.length;
        if (count === 0) await this.assertSelectableFolder(folder);
        return count;
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Return aggregate stats for a folder: total/unread (via STATUS, free), plus
   * scanned-envelope aggregations (oldest/newest/totalBytes). Scans up to
   * scanLimit UIDs (highest = most recent). Always includes scanned/truncated
   * so callers can detect partial results.
   */
  async folderStats(folder: string, scanLimit: number): Promise<FolderStats> {
    validateFolderPath(folder);
    if (!Number.isInteger(scanLimit) || scanLimit < 1 || scanLimit > 20000) {
      throw new Error("scanLimit must be an integer between 1 and 20000");
    }
    this.log(`[IMAP] Computing folder stats for ${folder} (scanLimit=${scanLimit})`);
    const client = this.createClient();
    try {
      await client.connect();
      const status = await client.status(folder, { messages: true, unseen: true });
      // status() resolves false when the server refuses STATUS.
      if (!status) throw new Error(`The server refused STATUS for ${folder}.`);
      const total = status.messages ?? 0;
      const unread = status.unseen ?? 0;

      const lock = await this.lockFolder(client, folder);
      try {
        const allUids = (await client.search({ all: true }, { uid: true })) || [];
        if (allUids.length === 0) await this.assertSelectableFolder(folder);
        const truncated = allUids.length > scanLimit;
        // Newest by date, not highest UID: on Bridge the two are unrelated.
        const scanUids = truncated
          ? (await this.uidsNewestFirst(client, allUids)).slice(0, scanLimit).map((r) => r.uid)
          : allUids;

        let oldest: Date | undefined;
        let newest: Date | undefined;
        let totalBytes = 0;
        let scanned = 0;

        if (scanUids.length > 0) {
          for await (const msg of client.fetch(
            uidSet(scanUids),
            { uid: true, envelope: true, size: true },
            { uid: true },
          )) {
            scanned += 1;
            if (msg.size) totalBytes += msg.size;
            const d = toDate(msg.envelope?.date);
            if (d) {
              if (!oldest || d < oldest) oldest = d;
              if (!newest || d > newest) newest = d;
            }
          }
        }

        return {
          folder,
          total,
          unread,
          scanned,
          truncated,
          scanLimit,
          oldest: oldest?.toISOString(),
          newest: newest?.toISOString(),
          totalBytes,
        };
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Return a frequency table of top senders. Buckets are keyed by lowercased
   * email address (falls back to lowercased name when address is empty).
   * Display name is carried forward from the latest seen entry that has one.
   * lastDate is the maximum date across all messages from that bucket.
   * Scans up to scanLimit UIDs (highest = most recent). `hasAttachment` is
   * stripped from criteria — use search_messages for that.
   */
  /**
   * Pick the most frequently observed display name for an address bucket.
   * Display names are attacker-controlled, so using the majority (rather than
   * first- or last-seen) prevents a single message with a spoofed `From` name
   * from poisoning the whole bucket label. Ties break lexicographically for
   * deterministic output.
   */
  private static pickDominantName(nameCounts: Map<string, number>): string | undefined {
    let best: string | undefined;
    let bestN = -1;
    for (const [name, n] of nameCounts) {
      if (n > bestN || (n === bestN && (best === undefined || name < best))) {
        best = name;
        bestN = n;
      }
    }
    return best;
  }

  async topSenders(
    folder: string,
    criteria: SearchCriteria,
    limit: number,
    scanLimit: number,
    options: { excludeSelf?: boolean; userAddress?: string } = {},
  ): Promise<TopSendersResult> {
    validateFolderPath(folder);
    if (!Number.isInteger(scanLimit) || scanLimit < 1 || scanLimit > 20000) {
      throw new Error("scanLimit must be an integer between 1 and 20000");
    }
    const userAddress = options.userAddress?.toLowerCase();
    const excludeSelf = Boolean(options.excludeSelf && userAddress);
    this.log(`[IMAP] Top senders for ${folder} (scanLimit=${scanLimit}, limit=${limit}, excludeSelf=${excludeSelf})`);
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        const allUids = await this.searchByCriteria(client, { ...criteria, hasAttachment: undefined });
        // Same guard as countMessages: "Folders"/"Labels" hold no mail (QA 2026-11-30).
        if (allUids.length === 0) await this.assertSelectableFolder(folder);
        const truncated = allUids.length > scanLimit;
        // Newest by date, not highest UID: on Bridge the two are unrelated.
        const scanUids = truncated
          ? (await this.uidsNewestFirst(client, allUids)).slice(0, scanLimit).map((r) => r.uid)
          : allUids;

        // Track display-name frequency per address; the label uses the most
        // frequent name (pickDominantName) so a single spoofed `From` name can't
        // poison the bucket — the address is always shown alongside.
        const buckets = new Map<string, { nameCounts: Map<string, number>; count: number; lastDate?: Date }>();
        let scanned = 0;

        if (scanUids.length > 0) {
          for await (const msg of client.fetch(uidSet(scanUids), { uid: true, envelope: true }, { uid: true })) {
            scanned += 1;
            const fromArr = msg.envelope?.from;
            if (!fromArr || fromArr.length === 0) continue;
            const f = fromArr[0];
            const addr = (f.address || "").toLowerCase();
            const key = addr || (f.name || "").toLowerCase();
            if (!key) continue;
            const existing = buckets.get(key);
            const d = toDate(msg.envelope?.date);
            if (existing) {
              existing.count += 1;
              if (f.name) existing.nameCounts.set(f.name, (existing.nameCounts.get(f.name) ?? 0) + 1);
              if (d && (!existing.lastDate || d > existing.lastDate)) existing.lastDate = d;
            } else {
              const nameCounts = new Map<string, number>();
              if (f.name) nameCounts.set(f.name, 1);
              buckets.set(key, { nameCounts, count: 1, lastDate: d });
            }
          }
        }

        let entries = [...buckets.entries()];
        let excludedSelf = 0;
        if (excludeSelf && userAddress) {
          excludedSelf = buckets.get(userAddress)?.count ?? 0;
          entries = entries.filter(([key]) => key !== userAddress);
        }
        const rows: TopSenderRow[] = entries
          .sort((a, b) => b[1].count - a[1].count)
          .slice(0, limit)
          .map(([key, v]) => {
            const name = ImapService.pickDominantName(v.nameCounts);
            const row: TopSenderRow = {
              from: name ? `${name} <${key}>` : key,
              count: v.count,
              lastDate: v.lastDate?.toISOString(),
            };
            if (userAddress) {
              row.direction = key === userAddress ? "self" : "received";
            }
            return row;
          });

        return { rows, scanned, truncated, scanLimit, excludedSelf };
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  /**
   * Resolve the thread members the same way a live thread op would see them,
   * for use by `dryRun` previews. Mirrors `threadOp`'s folder-scoping logic:
   * acrossFolders=true walks DEFAULT_THREAD_FOLDERS; acrossFolders=false
   * scopes to the seed message's folder via firstFolderForMessageId.
   */
  async previewThread(messageId: string, acrossFolders: boolean): Promise<ThreadMember[]> {
    const folders = acrossFolders ? undefined : await this.firstFolderForMessageId(messageId);
    const members = await this.getThreadByMessageId(messageId, 1000, folders);
    // Reroute All Mail-only orphans regardless of acrossFolders. The original
    // gate was acrossFolders=true, but the acrossFolders=false path hits the
    // same bug: when the seed message lives in a user folder (Archive, etc.),
    // firstFolderForMessageId returns ["All Mail"] (since it walks
    // INBOX/Sent/All Mail) and the live mutation against All Mail UIDs
    // silently no-ops under Proton's label model. Same root cause as the
    // acrossFolders=true case the helper was originally added for. The
    // internal filter in rerouteAllMailOrphans (orphans only) is the actual
    // gate — calls with healthy INBOX/Sent rows short-circuit immediately.
    const routed = await this.rerouteAllMailOrphans(members);
    if (acrossFolders) return routed;
    // The seed found only in All Mail means the walk ran in All Mail, which
    // holds the whole thread; rerouting then spread it over every folder.
    // Narrow scope means the seed's own folder (QA 2026-11-30: a reply in
    // another folder was in the default delete_thread).
    const want = messageId.replace(/^<|>$/g, "").toLowerCase();
    const seed = routed.find((m) => (m.messageId ?? "").replace(/^<|>$/g, "").toLowerCase() === want);
    const folder = (seed as { folder?: string } | undefined)?.folder;
    return folder ? routed.filter((m) => (m as { folder?: string }).folder === folder) : routed;
  }

  /**
   * Rewrite "All Mail"-only thread members to their actual storage folder.
   *
   * Background: the cross-folder walk surfaces messages by searching INBOX +
   * Sent + All Mail. When a thread member lives in a user folder (Archive,
   * Folders/X, etc.) and not in INBOX or Sent, the dedupe finds only the All
   * Mail copy and tags it `folder: "All Mail"` with `otherFolders: []`. A
   * subsequent move/delete against `All Mail` is a no-op under Proton's label
   * model — All Mail is a virtual aggregate, not a storage location, so
   * trying to remove the `\All` label fails silently. The thread op then
   * reports `0 affected, 1 notFound` even though the message exists.
   *
   * Fix: for each orphan member, scan the user mailbox list for a real folder
   * holding the Message-ID and rewrite the member's `folder` field to it.
   * Pay the extra IMAP round-trips only when the standard walk missed —
   * threads whose members were in INBOX/Sent never trigger this branch.
   *
   * Skipped folders: Labels/*, Starred and All Mail (views, not storage).
   * Trash is tried last, for members that exist only there.
   */
  private async rerouteAllMailOrphans<T extends MessageSummary & { folder?: string; otherFolders?: string[] }>(
    members: T[],
  ): Promise<T[]> {
    // A row counts as orphaned when (a) it lives in All Mail, (b) the dedupe
    // surfaced no other folder for the same Message-ID, AND (c) no other row
    // in the same result set carries the Message-ID in a real folder. The
    // last condition is defense-in-depth for callers/mocks that bypass the
    // dedupe path in `getThreadByMessageId` — the real implementation
    // collapses multi-folder copies into one row, but stubbed test paths can
    // return them as separate entries.
    const idsWithRealFolder = new Set<string>();
    for (const m of members) {
      if (m.messageId && m.folder && !/^all mail$/i.test(m.folder)) {
        idsWithRealFolder.add(m.messageId);
      }
    }
    const orphans = members.filter(
      (m) =>
        /^all mail$/i.test(m.folder ?? "") &&
        // Its only other copies (if any) are in All Mail too: alias copies
        // used to be merged into one such row and never rerouted.
        (m.otherFolders ?? []).every((f) => /^all mail$/i.test(f)) &&
        m.messageId &&
        !idsWithRealFolder.has(m.messageId),
    );
    if (orphans.length === 0) return members;

    const client = this.createClient();
    try {
      await client.connect();
      const mailboxes = await client.list();
      // Candidate folders: user-storage paths only. Drop Labels/* (additive)
      // and All Mail (virtual).
      // Starred (\\Flagged) is a view too: picking it made get_thread report
      // "@Starred" as a message's storage folder (QA 2026-11-25).
      const candidates = mailboxes.filter((mb) => !isViewMailbox(mb)).map((mb) => mb.path);
      // Trash last: a trashed thread exists nowhere else, and leaving it at
      // All Mail made delete_thread / move_thread refuse it while the dry run
      // promised to act (QA 2026-11-30). A copy in a real folder still wins.
      const trash =
        mailboxes.find((mb) => (mb.specialUse ?? "").toLowerCase() === "\\trash") ??
        mailboxes.find((mb) => /^trash$/i.test(mb.path));
      if (trash) candidates.push(trash.path);

      for (const orphan of orphans) {
        const mid = orphan.messageId!;
        let found: string | undefined;
        let foundUid: number | undefined;
        for (const folder of candidates) {
          try {
            const lock = await this.lockFolder(client, folder);
            try {
              let result = (await client.search({ header: { "Message-ID": mid } }, { uid: true })) || [];
              // Same Message-ID isn't the same message: keep the copy with
              // this orphan's Internal-Id when Bridge provides one.
              if (orphan.internalId && result.length > 0) {
                const ids = await this.internalIds(client, result);
                result = result.filter((u) => ids.get(u) === orphan.internalId);
              }
              if (result.length > 0) {
                found = folder;
                // Capture the UID *in this real folder* too. The orphan still
                // carries its All Mail UID, which is invalid in `found` — leaving
                // it would make the dry-run preview pair (e.g.) "Archive / UID
                // 189" where 189 is the All Mail UID, not Archive's. The live
                // path re-resolves by Message-ID so it was unaffected, but an
                // agent trusting the previewed pairing in a single-message tool
                // would target the wrong message. Take the highest UID (newest)
                // when a Message-ID somehow matches more than one row.
                foundUid = result[result.length - 1];
                break;
              }
            } finally {
              lock.release();
            }
          } catch {
            // Folder may have disappeared between list() and lockFolder() —
            // skip and keep looking.
          }
        }
        if (found) {
          orphan.folder = found;
          if (foundUid !== undefined) orphan.uid = foundUid;
        }
      }
      return members;
    } finally {
      await client.logout().catch(() => {});
    }
  }

  async moveThread(messageId: string, destination: string, acrossFolders: boolean): Promise<ThreadOpResult> {
    // Resolved once, before any folder is touched, so a missing destination
    // fails up front and "archive" matches the Archive skip below (QA 2026-11-30 fx52).
    destination = await this.resolveDestination(destination);
    return this.threadOp(messageId, acrossFolders, async (folder, uids) => {
      if (folder === destination) {
        // Skip self-move to avoid IMAP errors when one of the walked folders == destination.
        return { folder, affected: 0, notFound: [], skipped: `already in ${destination}` };
      }
      const r = await this.bulkMove(folder, uids, destination);
      return {
        folder,
        affected: r.moved,
        notFound: r.notFound,
        failed: r.failed,
        ...(r.newUids.length ? { newUids: r.newUids, newUidsIn: r.destination } : {}),
      };
    });
  }

  async deleteThread(messageId: string, permanent: boolean, acrossFolders: boolean): Promise<ThreadOpResult> {
    const trash = permanent ? undefined : ((await this.getSpecialFolders()).trash ?? "Trash");
    return this.threadOp(messageId, acrossFolders, async (folder, uids) => {
      // Already in Trash: nothing to move.
      if (trash !== undefined && folder.toLowerCase() === trash.toLowerCase()) {
        return { folder, affected: 0, notFound: [], skipped: `already in ${trash}` };
      }
      const r = await this.bulkDelete(folder, uids, permanent);
      return {
        folder,
        affected: r.deleted,
        notFound: r.notFound,
        failed: r.failed,
        ...(r.newUids?.length ? { newUids: r.newUids, newUidsIn: r.destination } : {}),
      };
    });
  }

  async flagThread(
    messageId: string,
    add: string[],
    remove: string[],
    acrossFolders: boolean,
  ): Promise<ThreadOpResult> {
    assertNoFlagOverlap(add, remove);
    return this.threadOp(messageId, acrossFolders, async (folder, uids) => {
      const r = await this.bulkUpdateFlags(folder, uids, add, remove);
      return { folder, affected: r.affected, notFound: r.notFound, notApplied: r.notAppliedUids };
    });
  }

  /**
   * Re-resolve current UIDs in `folder` for any of the given Message-IDs. Used
   * by threadOp to sidestep stale-UID accounting on Proton's label model: when
   * a thread member is moved out of one folder, Proton applies the change to
   * the message, so other folders' views change too, on Bridge's schedule
   * (e.g. moving from INBOX to Trash drops the INBOX copy; All Mail, which
   * includes Trash on Bridge, keeps listing it). If we operated on
   * upfront-snapshotted UIDs we'd see them as `notFound` even though the
   * underlying message did move. Re-resolving by Message-ID at the moment we
   * touch each folder produces accurate per-folder accounting.
   */
  private async resolveUidsByMessageIds(folder: string, messageIds: string[]): Promise<number[]> {
    if (messageIds.length === 0) return [];
    const client = this.createClient();
    try {
      await client.connect();
      const lock = await this.lockFolder(client, folder);
      try {
        const uids = new Set<number>();
        for (const mid of messageIds) {
          if (!mid) continue;
          const found = await client.search({ header: { "Message-ID": mid } }, { uid: true });
          if (found && found.length > 0) for (const u of found) uids.add(u);
        }
        return [...uids];
      } finally {
        lock.release();
      }
    } finally {
      await client.logout().catch(() => {});
    }
  }

  private async threadOp(
    messageId: string,
    acrossFolders: boolean,
    op: (folder: string, uids: number[]) => Promise<PerFolderResult>,
  ): Promise<ThreadOpResult> {
    // Gather the thread membership upfront — both UIDs (for the dry-run path,
    // which calls previewThread separately) and Message-IDs (for per-folder
    // re-resolution at mutation time). Each member carries its folder tag and
    // Message-ID via MessageSummary.
    const members = await this.previewThread(messageId, acrossFolders);

    // Group by folder, deduping Message-IDs since labeled-self threads can
    // surface the same Message-ID twice in the same folder under different UIDs.
    const messageIdsByFolder = new Map<string, Set<string>>();
    for (const m of members) {
      const folder = (m as MessageSummary & { folder?: string }).folder ?? "INBOX";
      const mid = m.messageId ?? "";
      if (!mid) continue;
      const set = messageIdsByFolder.get(folder) ?? new Set<string>();
      set.add(mid);
      messageIdsByFolder.set(folder, set);
    }

    const perFolder: PerFolderResult[] = [];
    let total = 0;
    for (const [folder, messageIds] of messageIdsByFolder.entries()) {
      try {
        // Re-resolve UIDs in this folder *now*, after any prior-folder operations
        // have cascaded through Proton's label model. Empty result means the
        // messages this folder claimed to contain are already gone — report as
        // a clean 0/0, not as spurious notFound entries.
        const currentUids = await this.resolveUidsByMessageIds(folder, [...messageIds]);
        if (currentUids.length === 0) {
          perFolder.push({ folder, affected: 0, notFound: [], gone: true });
          continue;
        }
        const r = await op(folder, currentUids);
        perFolder.push(r);
        total += r.affected;
      } catch (err) {
        perFolder.push({
          folder,
          affected: 0,
          notFound: [],
          error: err instanceof Error ? err.message : String(err),
        });
      }
    }
    // Every copy outside the folders acted on: Proton applies the change to
    // the message, so these change too. All Mail always holds a copy, so it
    // says nothing.
    const actedOn = new Set(messageIdsByFolder.keys());
    const alsoAffected: MailboxCopy[] = [];
    for (const m of members as ThreadMember[]) {
      for (const c of m.copies ?? []) {
        if (!actedOn.has(c.folder) && !/^all mail$/i.test(c.folder)) alsoAffected.push(c);
      }
    }
    return { perFolder, total, alsoAffected };
  }

  private async firstFolderForMessageId(messageId: string): Promise<string[] | undefined> {
    // Walk DEFAULT_THREAD_FOLDERS, return the first one where the message-id is found, as a single-element list.
    for (const folder of DEFAULT_THREAD_FOLDERS) {
      const uid = await this.findByMessageId(folder, messageId).catch(() => undefined);
      if (uid !== undefined) return [folder];
    }
    return undefined; // caller will use DEFAULT_THREAD_FOLDERS as fallback
  }

  /**
   * Attach a ~200-char body preview (snippet) to each MessageSummary in place.
   * Downloads text/plain (preferred) or stripped text/html for each message.
   * On any per-message failure, sets snippet to "" rather than propagating the error.
   * Must be called while the mailbox lock is held (uses the same client connection).
   */
  private async attachSnippets(client: ImapFlow, messages: MessageSummary[]): Promise<void> {
    for (const msg of messages) {
      try {
        const meta = await client.fetchOne(String(msg.uid), { uid: true, bodyStructure: true }, { uid: true });
        if (!meta || !meta.bodyStructure) {
          msg.snippet = "";
          continue;
        }
        const textPart = findPartNumber(meta.bodyStructure, "text/plain");
        const htmlPart = findPartNumber(meta.bodyStructure, "text/html");
        let raw = "";
        if (textPart) {
          raw = await this.downloadPart(client, msg.uid, textPart);
        } else if (htmlPart) {
          raw = stripHtml(await this.downloadPart(client, msg.uid, htmlPart));
        }
        const collapsed = raw.replace(/\s+/g, " ").trim();
        msg.snippet = truncateText(collapsed, 200);
      } catch {
        msg.snippet = "";
      }
    }
  }

  private toSummary(msg: FetchMessageObject): MessageSummary {
    return {
      uid: msg.uid,
      subject: msg.envelope?.subject || "",
      from: formatAddress(msg.envelope?.from),
      to: formatAddress(msg.envelope?.to),
      date: isoDate(msg.envelope?.date),
      flags: msg.flags ? [...msg.flags] : [],
      messageId: msg.envelope?.messageId || "",
    };
  }
}
