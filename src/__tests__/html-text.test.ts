import { describe, it, expect } from "vitest";
import { htmlToText, textToHtml } from "../html-text.js";

describe("htmlToText (QA 2026-11-30 fx52)", () => {
  it("keeps table rows and cells apart", () => {
    expect(htmlToText("<table><tr><td>A</td><td>B</td></tr><tr><td>1</td><td>2</td></tr></table>")).toBe(
      "A | B\n1 | 2",
    );
    expect(
      htmlToText(
        "<table><thead><tr><th>Col A</th><th>Col B</th></tr></thead><tbody><tr><td>a1</td><td>10</td></tr></tbody></table>",
      ),
    ).toBe("Col A | Col B\na1 | 10");
  });

  it("leaves a newsletter's layout tables as plain paragraphs", () => {
    const html =
      '<table><tr><td><table><tr><td><h1>News</h1><p>One.</p><p>Two.</p></td></tr><tr><td><img src="x.png"></td><td><a href="https://e.com/a">More</a></td></tr><tr><td>&nbsp;</td></tr></table></td></tr></table>';
    expect(htmlToText(html)).toBe("News\n\nOne.\n\nTwo.\n\nMore [https://e.com/a]");
  });

  it("keeps heading case", () => {
    expect(htmlToText("<h2>Release notes</h2><p>x</p>")).toBe("Release notes\n\nx");
  });

  it("drops text a reader wouldn't see", () => {
    expect(
      htmlToText(
        '<p>shown</p><div hidden>H1</div><noscript>H2</noscript><span style="display:none">H3</span><div style="display: none">H4</div>',
      ),
    ).toBe("shown");
  });

  it("keeps list nesting and code indentation", () => {
    const out = htmlToText("<ul><li>one<ul><li>two</li></ul></li></ul><pre><code>if x:\n    y()</code></pre>");
    expect(out).toContain("* one\n   * two");
    expect(out).toContain("if x:\n    y()");
  });

  it("stripUrls drops hrefs", () => {
    expect(htmlToText('<a href="https://e.com/x">Go</a>', { stripUrls: true })).toBe("Go");
    expect(htmlToText('<a href="https://e.com/x">Go</a>')).toBe("Go [https://e.com/x]");
  });
});

describe("textToHtml (HTML reply quotes, QA 2026-11-30 fx52)", () => {
  it("keeps indentation and column spacing, escapes, one <br> per line", () => {
    expect(textToHtml("* one\n   * two\n\tx  <y>")).toBe(
      "* one<br>\n&nbsp;&nbsp;&nbsp;* two<br>\n&nbsp;&nbsp;&nbsp;&nbsp;x&nbsp;&nbsp;&lt;y&gt;",
    );
    expect(textToHtml('a "b" & c')).toBe("a &quot;b&quot; &amp; c");
  });
});

describe("htmlToText: block content in cells", () => {
  it("separates a two-column layout of paragraphs without a stray bar", () => {
    const out = htmlToText("<table><tr><td><p>Left</p></td><td><p>Right</p></td></tr></table>");
    expect(out).toContain("Left");
    expect(out).toContain("Right");
    expect(out).not.toMatch(/^\s*\|\s*$|\|\s*$|^\s*\|/m);
  });
});

/** Hostile HTML from a received email must not stall or crash the server (release review 2026-11-30). */
describe("htmlToText: hostile input", () => {
  const timed = (html: string) => {
    const t = Date.now();
    const out = htmlToText(html);
    return { out, ms: Date.now() - t };
  };

  it("converts a row of 40,000 empty cells in linear time", () => {
    const { out, ms } = timed(`<table><tr><td>a</td>${"<td></td>".repeat(40_000)}<td>b</td></tr></table>`);
    expect(out).toBe("a | b");
    expect(ms).toBeLessThan(3000);
  });

  it("trims a long run of spaces quickly", () => {
    const { out, ms } = timed(`<pre>${" ".repeat(200_000)}x</pre>`);
    expect(out.trim()).toBe("x");
    expect(ms).toBeLessThan(3000);
  });

  it("survives deep nesting", () => {
    const { out } = timed(`${"<div>".repeat(5000)}deep${"</div>".repeat(5000)}<p>after</p>`);
    expect(out).toContain("after");
  });

  // About 2 s when linear, so the budget leaves room for a busy machine (it
  // missed 3 s at a load average of 72); the quadratic version takes minutes.
  it("converts deep nesting inside a table cell in linear time", { timeout: 30_000 }, () => {
    const d = 40_000;
    const { out, ms } = timed(
      `<table><tr><td>a</td><td>${"<span>".repeat(d)}x${"</span>".repeat(d)}</td></tr></table>`,
    );
    expect(out).toMatch(/^a/);
    expect(ms).toBeLessThan(15_000);
  });

  it("cuts oversized HTML and says so", { timeout: 30_000 }, () => {
    const { out, ms } = timed(`<p>${"word ".repeat(1_000_000)}</p>`);
    expect(out).toMatch(/\[HTML over 2,000,000 characters; the rest was not converted\]$/);
    expect(ms).toBeLessThan(5000);
  });
});
