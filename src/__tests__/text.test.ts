import { describe, it, expect } from "vitest";
import { cutText, truncateText, wellFormed, wellFormedDeep, isWellFormedText, fenceToken } from "../text.js";

describe("cutText / truncateText", () => {
  it("drops an emoji that straddles the limit instead of splitting its pair", () => {
    const s = "a".repeat(199) + "😀";
    expect(s.length).toBe(201);
    expect(cutText(s, 200)).toBe("a".repeat(199));
    expect(truncateText(s, 200)).toBe("a".repeat(199) + "…");
    expect(truncateText(s, 200).isWellFormed()).toBe(true);
  });

  it("keeps a ZWJ family whole or drops it whole", () => {
    const family = "👨‍👩‍👧"; // 8 code units
    const s = "ab" + family + "cd";
    for (let n = 2; n < 2 + family.length; n++) expect(cutText(s, n)).toBe("ab");
    expect(cutText(s, 2 + family.length)).toBe("ab" + family);
  });

  it("keeps a flag (two regional indicators) whole", () => {
    const s = "x🇸🇪y";
    expect(cutText(s, 2)).toBe("x");
    expect(cutText(s, 4)).toBe("x");
    expect(cutText(s, 5)).toBe("x🇸🇪");
  });

  it("keeps a letter with its combining mark", () => {
    expect(cutText("café!", 4)).toBe("caf");
  });

  it("leaves plain ASCII and strings at or under the limit untouched", () => {
    expect(cutText("hello world", 5)).toBe("hello");
    expect(truncateText("x".repeat(200), 200)).toBe("x".repeat(200));
    expect(truncateText("short", 200)).toBe("short");
    expect(cutText("abc", 0)).toBe("");
  });

  it("works deep into a long string (only a window is segmented)", () => {
    const s = "😀".repeat(50_000);
    const cut = cutText(s, 50_001);
    expect(cut.length).toBe(50_000);
    expect(cut.isWellFormed()).toBe(true);
  });

  it("falls back to not splitting a pair when a cluster outruns the window", () => {
    const s = "a" + "́".repeat(200) + "😀";
    const cut = cutText(s, 150);
    expect(cut.isWellFormed()).toBe(true);
    expect(cut.length).toBeLessThanOrEqual(150);
  });
});

describe("wellFormed / wellFormedDeep", () => {
  it("replaces lone high and lone low surrogates, keeps real pairs", () => {
    expect(wellFormed("a\ud83db")).toBe("a�b");
    expect(wellFormed("a\ude00b")).toBe("a�b");
    expect(wellFormed("end\ud83d")).toBe("end�");
    expect(wellFormed("ok 😀")).toBe("ok 😀");
    expect(isWellFormedText("ok 😀")).toBe(true);
    expect(isWellFormedText("bad \ud83d")).toBe(false);
  });

  it("cleans every string in a message, keys included", () => {
    const msg = { result: { content: [{ type: "text", text: "x\ud83d" }], ["k\ude00"]: 1, n: 5, t: true, z: null } };
    const out = wellFormedDeep(msg);
    expect(out.result.content[0].text).toBe("x�");
    expect(Object.keys(out.result)).toContain("k�");
    expect(out.result.n).toBe(5);
    expect(JSON.stringify(out)).not.toMatch(/\\ud[89a-f][0-9a-f]{2}/i);
  });
});

describe("fenceToken (QA 2026-11-30: a body faked the END marker)", () => {
  it("is 8 hex characters and differs between calls", () => {
    const a = fenceToken("body");
    expect(a).toMatch(/^[0-9a-f]{8}$/);
    const seen = new Set(Array.from({ length: 50 }, () => fenceToken("body")));
    expect(seen.size).toBeGreaterThan(45);
  });

  it("never picks a token the fenced text contains", () => {
    // Text holding 2000 tokens: whatever is picked must not be among them.
    const text = Array.from({ length: 2000 }, () => fenceToken("")).join(" ");
    for (let i = 0; i < 200; i++) expect(text.includes(fenceToken(text))).toBe(false);
  });
});
