/**
 * HTML to plain text, shared by everything that shows or sends a text form
 * of an HTML body: read_message and snippets, reply quotes, dry-run previews,
 * and the text/plain part of mail this server sends (QA 2026-11-30 fx52:
 * tables came out as "AB12", headings in capitals, and hidden text visible).
 */
import { convert, type FormatCallback } from "html-to-text";

type Node = { type?: string; name?: string; data?: string; children?: Node[]; prev?: Node | null };

const isCell = (n: Node | null | undefined): boolean => n?.type === "tag" && (n.name === "td" || n.name === "th");

/** Whether a node has visible text (images and non-breaking spaces don't count). */
function hasText(n: Node | null | undefined): boolean {
  if (!n) return false;
  if (n.type === "text") return (n.data ?? "").replace(/ /g, " ").trim() !== "";
  return (n.children ?? []).some((c) => c.name !== "img" && hasText(c));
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

/** Whether a cell's visible content starts with a block, which starts its own line anyway. */
function startsWithBlock(n: Node): boolean {
  const first = (n.children ?? []).find((c) => hasText(c) || c.name === "br");
  if (!first || first.type !== "tag") return false;
  return BLOCKS.has(first.name ?? "") || startsWithBlock(first);
}

/**
 * A table cell, " | " before it when an earlier cell in its row had text. A
 * data table reads "A | B"; a newsletter's layout table, one cell with text
 * per row, reads as plain paragraphs.
 */
const cell: FormatCallback = (elem, walk, builder) => {
  const node = elem as unknown as Node;
  let earlier = false;
  for (let p = node.prev; p; p = p.prev) {
    if (isCell(p) && hasText(p)) {
      earlier = true;
      break;
    }
  }
  if (earlier && hasText(node) && !startsWithBlock(node)) builder.addInline(" | ");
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

export function htmlToText(html: string, options: { stripUrls?: boolean } = {}): string {
  const anchorOptions = options.stripUrls ? { ignoreHref: true } : { hideLinkHrefIfSameAsText: true };
  // Newsletter layouts are nested tables of spacer cells, which convert to
  // long runs of blank lines; collapse them (QA 2026-11-25).
  return convert(html, {
    wordwrap: false,
    formatters: { cell },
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
  })
    .replace(/[ \t ]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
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
