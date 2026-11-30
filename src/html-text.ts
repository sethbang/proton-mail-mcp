/**
 * HTML to plain text, shared by everything that shows or sends a text form
 * of an HTML body: read_message and snippets, reply quotes, dry-run previews,
 * and the text/plain part of mail this server sends (QA 2026-11-30 fx52:
 * tables came out as "AB12", headings in capitals, and hidden text visible).
 *
 * The HTML usually comes from a received email, so it is hostile input: the
 * conversion must stay linear in its size and must not recurse on its depth
 * (release review 2026-11-30: a row of 40,000 empty cells took 16 s, 200,000
 * spaces in a <pre> took 104 s, and 5,000 nested <div>s overflowed the stack).
 */
import { convert, type FormatCallback } from "html-to-text";

type Node = {
  type?: string;
  name?: string;
  data?: string;
  children?: Node[];
  parent?: Node | null;
};

/** Longest HTML converted, in characters; the rest is dropped with a note. */
const MAX_HTML_CHARS = 2_000_000;
/** How deep the converter descends into the DOM; deeper content is left out. */
const MAX_DEPTH = 200;

/** Whether a node has visible text (images and non-breaking spaces don't count). Iterative, for deep HTML. */
function hasText(root: Node | null | undefined): boolean {
  const stack: Node[] = root ? [root] : [];
  while (stack.length > 0) {
    const n = stack.pop() as Node;
    if (n.type === "text") {
      if ((n.data ?? "").replace(/ /g, " ").trim() !== "") return true;
      continue;
    }
    for (const c of n.children ?? []) if (c.name !== "img") stack.push(c);
  }
  return false;
}

const BLOCKS = new Set([
  "p",
  "div",
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "ul",
  "ol",
  "table",
  "blockquote",
  "pre",
  "br",
  "hr",
]);

/** How deep startsWithBlock looks for a leading block; real cells need one or two levels. */
const BLOCK_SEARCH_DEPTH = 10;

/**
 * Whether a cell's visible content starts with a block, which starts its own
 * line anyway. Each level checks its children for text, so the search stops
 * after a few levels: unbounded, a cell of N nested spans cost N².
 */
function startsWithBlock(cell: Node): boolean {
  let cur: Node = cell;
  for (let level = 0; level < BLOCK_SEARCH_DEPTH; level++) {
    const first = (cur.children ?? []).find((c) => hasText(c) || c.name === "br");
    if (!first || first.type !== "tag") return false;
    if (BLOCKS.has(first.name ?? "")) return true;
    cur = first;
  }
  return false;
}

/**
 * Rows that already had a cell with text, recorded as cells are formatted
 * (in document order). Looking back over earlier sibling cells instead made
 * a row of N empty cells cost N².
 */
const rowsWithText = new WeakMap<object, true>();

/**
 * A table cell, " | " before it when an earlier cell in its row had text. A
 * data table reads "A | B"; a newsletter's layout table, one cell with text
 * per row, reads as plain paragraphs.
 */
const cell: FormatCallback = (elem, walk, builder) => {
  const node = elem as unknown as Node;
  const row: object = node.parent ?? node;
  if (hasText(node)) {
    if (rowsWithText.has(row) && !startsWithBlock(node)) builder.addInline(" | ");
    rowsWithText.set(row, true);
  }
  walk(elem.children, builder);
};

const HEADINGS = ["h1", "h2", "h3", "h4", "h5", "h6"].map((selector) => ({
  selector,
  options: { uppercase: false },
}));

/** Elements a mail reader doesn't show; their text isn't part of what the message says. */
const HIDDEN = ["[hidden]", "noscript", '[style*="display:none"]', '[style*="display: none"]'].map((selector) => ({
  selector,
  format: "skip",
}));

/** Each line without trailing spaces, tabs and NBSPs, in one pass (a regex for this was quadratic). */
function trimLineEnds(text: string): string {
  return text
    .split("\n")
    .map((line) => {
      let end = line.length;
      while (end > 0) {
        const c = line.charCodeAt(end - 1);
        if (c !== 32 && c !== 9 && c !== 0xa0) break;
        end--;
      }
      return line.slice(0, end);
    })
    .join("\n");
}

export function htmlToText(html: string, options: { stripUrls?: boolean } = {}): string {
  const cut = html.length > MAX_HTML_CHARS;
  const input = cut ? html.slice(0, MAX_HTML_CHARS) : html;
  const anchorOptions = options.stripUrls ? { ignoreHref: true } : { hideLinkHrefIfSameAsText: true };
  const text = convert(input, {
    wordwrap: false,
    formatters: { cell },
    // Our own cap above replaces maxInputLength, which logs to stderr.
    limits: { maxDepth: MAX_DEPTH, maxInputLength: undefined },
    selectors: [
      { selector: "a", options: anchorOptions },
      { selector: "img", format: "skip" },
      { selector: "table", format: "block" },
      { selector: "tr", format: "block", options: { leadingLineBreaks: 1, trailingLineBreaks: 1 } },
      { selector: "td", format: "cell" },
      { selector: "th", format: "cell" },
      ...HEADINGS,
      ...HIDDEN,
    ],
  });
  // Newsletter layouts are nested tables of spacer cells, which convert to
  // long runs of blank lines; collapse them (QA 2026-11-25).
  const out = trimLineEnds(text)
    .replace(/\n{3,}/g, "\n\n")
    .trim();
  return cut ? `${out}\n\n[HTML over 2,000,000 characters; the rest was not converted]` : out;
}

/**
 * Plain text as HTML that looks the same: escaped, a <br> per line, and
 * leading or repeated spaces kept, so list nesting, code indentation and
 * table columns survive in an HTML reply quote (QA 2026-11-30 fx52).
 */
export function textToHtml(text: string): string {
  return text
    .split("\n")
    .map((line) =>
      line
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/\t/g, "    ")
        .replace(/^ +| {2,}/g, (m) => "&nbsp;".repeat(m.length)),
    )
    .join("<br>\n");
}
