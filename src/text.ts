/**
 * Text helpers that keep strings valid Unicode.
 *
 * JavaScript strings are UTF-16, and slice() counts code units, so a cut at a
 * fixed length can split an emoji's surrogate pair. JSON.stringify then writes
 * the lone half as "\ud83d", which strict JSON parsers (pydantic-core, used by
 * the official Python MCP SDK) reject, losing the whole reply.
 */
import { randomBytes } from "node:crypto";

/** Unpaired surrogates: a high not followed by a low, or a low not preceded by a high. */
const LONE_SURROGATE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g;

/** Replace every unpaired surrogate with U+FFFD (what String#toWellFormed does). */
export function wellFormed(s: string): string {
  return s.replace(LONE_SURROGATE, "�");
}

/** True when the string has no unpaired surrogate. */
export function isWellFormedText(s: string): boolean {
  LONE_SURROGATE.lastIndex = 0;
  return !LONE_SURROGATE.test(s);
}

/**
 * Every string in a JSON-like value (keys too) made well-formed. Objects and
 * arrays are copied; anything else is returned as is.
 */
export function wellFormedDeep<T>(value: T): T {
  if (typeof value === "string") return wellFormed(value) as T;
  if (Array.isArray(value)) return value.map((v) => wellFormedDeep(v)) as T;
  if (value && typeof value === "object" && Object.getPrototypeOf(value) === Object.prototype) {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value)) out[wellFormed(k)] = wellFormedDeep(v);
    return out as T;
  }
  return value;
}

const segmenter = new Intl.Segmenter(undefined, { granularity: "grapheme" });

/**
 * The longest prefix of `s` that is at most `max` UTF-16 code units and ends
 * on a grapheme boundary, so neither a surrogate pair nor a cluster (ZWJ
 * family, flag, letter plus combining mark) is cut. Only a small window
 * around the cut is segmented, so this is cheap on long bodies.
 */
export function cutText(s: string, max: number): string {
  if (s.length <= max) return s;
  if (max <= 0) return "";
  const start = Math.max(0, max - 64);
  const window = s.slice(start, Math.min(s.length, max + 16));
  let cut = -1;
  for (const { index } of segmenter.segment(window)) {
    const at = start + index;
    if (at > max) break;
    // A boundary at the very start of the window is only real when the window
    // starts the string; otherwise it may sit inside a cluster.
    if (index > 0 || start === 0) cut = at;
  }
  if (cut < 0) {
    // No boundary in the window (e.g. a long run of combining marks): fall
    // back to not splitting a surrogate pair.
    cut = max;
    const code = s.charCodeAt(cut - 1);
    if (code >= 0xd800 && code <= 0xdbff) cut--;
  }
  return s.slice(0, cut);
}

/** cutText plus "…" when anything was cut. */
export function truncateText(s: string, max: number, suffix = "…"): string {
  return s.length <= max ? s : cutText(s, max) + suffix;
}

/**
 * A random token for the BEGIN/END UNTRUSTED markers around sender text, one
 * the text doesn't contain, so the text can't fake the END marker.
 */
export function fenceToken(content: string): string {
  let token: string;
  do token = randomBytes(4).toString("hex");
  while (content.includes(token));
  return token;
}

/** "1 message", "2 messages". */
export function plural(n: number, word: string): string {
  return `${n} ${word}${n === 1 ? "" : "s"}`;
}
