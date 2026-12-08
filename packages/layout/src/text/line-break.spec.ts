import { describe, expect, it } from "vitest";

import { fakeFontMetrics, installFakeCanvas } from "../../test/fake-canvas";
import { type LayoutInline, type LayoutTextStyle } from "../layout-doc";
import type { LaidOutLineItem } from "../layout-result";
import { packLines } from "./line-break";
import { TextMeasurer } from "./measure";

installFakeCanvas();
const measurer = new TextMeasurer(fakeFontMetrics);

// Synthetic world: latin grapheme = em/2, CJK = em, space = em/4 (16px em →
// 8 / 16 / 4). All expected widths below are hand-derived from that.
const latin: LayoutTextStyle = { family: "serif", sizePx: 16 };
const timesNewRoman: LayoutTextStyle = { family: "Times New Roman", sizePx: 16 };
const cjk: LayoutTextStyle = { family: { latin: "serif", eastAsia: "SimSun" }, sizePx: 16 };

const text = (t: string, style: LayoutTextStyle = latin): LayoutInline => ({
  kind: "text",
  text: t,
  style,
});

function pack(
  inline: LayoutInline[],
  width: number,
  opts: Partial<Parameters<typeof packLines>[1]> = {},
) {
  return packLines(inline, {
    measurer,
    width,
    lineHeight: ({ naturalPx }) => naturalPx,
    ...opts,
  });
}

const textsOf = (line: { items: LaidOutLineItem[] }): string => {
  const out: string[] = [];
  for (const item of line.items) if (item.kind === "text") out.push(item.text);
  return out.join("");
};

describe("packLines", () => {
  it("wraps Latin text at word boundaries", () => {
    // "Hello world" = 10 letters + 1 space = 84px; one more letter overflows.
    // pretext keeps the line-final space (it hangs invisibly past the right
    // edge when painted) — assert through trimEnd for the break position.
    const lines = pack([text("Hello world foo")], 84.5);
    expect(lines).toHaveLength(2);
    expect(textsOf(lines[0]).trimEnd()).toBe("Hello world");
    expect(textsOf(lines[1])).toBe("foo");
  });

  it("lets the next word fit when only the hanging line-final space overflows", () => {
    // "aaa" = 24px and "bbb" = 24px. The line-final space hangs only while
    // the line ends there. Once "bbb" joins, it becomes the required
    // interword gap, so the visible width is 52px and Word wraps before it.
    const lines = pack([text("aaa bbb ccc")], 50);
    expect(textsOf(lines[0])).toBe("aaa ");
    expect(textsOf(lines[1])).toBe("bbb ");
    expect(textsOf(lines[2])).toBe("ccc");
  });

  it("does not let the following word ride the hanging-space re-query", () => {
    // "aa " = 20px, "bb" = 16px, "c" = 8px. The interword space is required
    // when "bb" joins, so line 0 is 36px and wraps before "bb"; the re-query
    // must not turn the hanging space into free slack.
    const lines = pack([text("aa bb c dddddddd")], 32);
    expect(textsOf(lines[0])).toBe("aa ");
    expect(textsOf(lines[1])).toBe("bb c ");
    expect(textsOf(lines[2])).toBe("dddd");
    expect(textsOf(lines[3])).toBe("dddd");
  });

  it("hangs a separate preserved space found inside a wrapped range", () => {
    // The base range "aa b" fills 36px and has no trailing space, but the
    // next author run is a preserved space. That space may hang once it is
    // included; its visible width still matches the wrapping budget.
    const lines = pack([text("aa b"), text(" "), text("c")], 36);
    expect(textsOf(lines[0])).toBe("aa b ");
    expect(textsOf(lines[1])).toBe("c");
  });

  it("keeps a preserved space at the start of the next run when it fits", () => {
    const firstText = "to";
    const secondText = " make no more than fifty (50) additional copies of ";
    const first = text(firstText, timesNewRoman);
    const second = text(secondText, timesNewRoman);
    const natural = measurer.widthOf(`${firstText}${secondText}`, timesNewRoman);
    const trailingSpace = measurer.widthOf(" ", timesNewRoman);
    const lines = pack([first, second], natural - trailingSpace + 0.1);
    expect(lines).toHaveLength(1);
    expect(textsOf(lines[0])).toBe(`${firstText}${secondText}`);
  });

  it("hangs a line-final comma after the hanging-space re-query", () => {
    // At 44px, "aaa " ends the base greedy line because the required gap plus
    // "bb" is 48px. The re-query must treat that gap as required, while still
    // allowing the new line's comma to hang: 24 + 4 + 16 + 8 = 52px.
    const lines = pack([text("aaa bb, dddd")], 44);
    expect(textsOf(lines[0]).trimEnd()).toBe("aaa bb,");
    expect(textsOf(lines[1])).toBe("dddd");
  });

  it("breaks CJK between characters", () => {
    // 5 CJK chars = 80px; the 6th overflows.
    const lines = pack([text("中文测试中文后续", cjk)], 80.5);
    expect(lines.map(textsOf)).toEqual(["中文测试中", "文后续"]);
  });

  it("continues CJK wrapping across author runs", () => {
    const lines = pack([text("中文", cjk), text("测试中文后续", cjk)], 80.5);
    expect(lines.map(textsOf)).toEqual(["中文测试中", "文后续"]);
  });

  it("hangs a trailing closing punctuation past the right edge", () => {
    // 6 CJK = 96px; at 88px the fit takes 5 chars and the 6th (、) would start
    // the next line — forbidden (kinsoku), so without overflowPunct the break
    // pushes back to 4 chars. w:overflowPunct (Word default) instead lets the
    // closer join line 0 and hang: 5 chars + 、 beyond the edge.
    const lines = pack([text("中文测试字、下一行", cjk)], 88);
    expect(textsOf(lines[0])).toBe("中文测试字、");
    expect(lines[0].hangPx).toBeCloseTo(16, 5);
    expect(textsOf(lines[1])).toBe("下一行");
    // A non-punct tail must not hang: the same width without a closer keeps
    // the plain kinsoku push-back.
    const plain = pack([text("中文测试字再下", cjk)], 88);
    expect(textsOf(plain[0])).toBe("中文测试字");
    expect(plain[0].hangPx).toBeUndefined();
  });

  it("pulls Latin closing punctuation onto the preceding word", () => {
    // Four latin glyphs fill 32px exactly. Without the Word rule, the next
    // run opens a new line with its comma; Word keeps the comma hanging on
    // line one and starts line two with the following word.
    const lines = pack([text("abcd"), text(", ef")], 32);
    expect(lines.map(textsOf).map((line) => line.trimEnd())).toEqual(["abcd,", "ef"]);
    expect(lines[0].hangPx).toBeCloseTo(8, 5);
  });

  it("keeps a word split across runs unbroken", () => {
    // "cd" and "efg" are separate author runs, but no whitespace separates
    // them. Their combined word does not fit after "ab "; the run boundary
    // must not fake a break between "cd" and "efg".
    const lines = pack([text("ab "), text("cd"), text("efg")], 48);
    expect(lines.map(textsOf)).toEqual(["ab ", "cdefg"]);
  });

  it("keeps a longer line when looking past its trailing space would shorten it", () => {
    const inline = [text("aaa aaa aaa"), text("’"), text("ll want to edit")];
    expect(pack(inline, 64).map(textsOf)).toEqual(["aaa aaa ", "aaa’ll ", "want to ", "edit"]);
  });

  it("squeezes a CJK line that misses fitting by a hair (compressPunctuation)", () => {
    // Corpus-verified (honor table): a 17-char run — 16 chars + a mid-run 、,
    // natural 272px against a 269px column — renders ONE line with advances
    // squeezed ~1% (Word's compressPunctuation), not two.
    const lines = pack([text("测试机关名称、下级行政管理部门测试", cjk)], 269);
    expect(lines).toHaveLength(1);
    expect(lines[0].hangPx).toBeUndefined();
    // The re-spaced fragments fill the column: the last one ends at the edge.
    const texts = lines[0].items.filter(
      (i): i is Extract<LaidOutLineItem, { kind: "text" }> => i.kind === "text",
    );
    const last = texts[texts.length - 1]!;
    expect(last.xPx + last.widthPx).toBeGreaterThan(268);
    // The factor is carried on the line — the painter compresses glyph
    // advances and the caret map distributes boundaries by it.
    expect(lines[0].advanceScale).toBeDefined();
    expect(lines[0].advanceScale!).toBeLessThan(1);
    expect(lines[0].advanceScale!).toBeGreaterThanOrEqual(0.96);
    // A genuinely overflowing run still wraps — the 4% bound holds.
    const over = pack([text("测试机关名称、下级行政管理部门测试人员名单", cjk)], 269);
    expect(over.length).toBeGreaterThan(1);
  });

  it("does not compress a Latin line to fit its next whole word", () => {
    // Latin text does not use w:characterSpacingControl=compressPunctuation.
    // 52px is only 3% over this 50.5px line, which used to trigger the
    // Times New Roman-specific squeeze path.
    const lines = pack([text("abcd ef", timesNewRoman)], 50.5);
    expect(lines).toHaveLength(2);
    expect(textsOf(lines[0])).toBe("abcd ");
    expect(textsOf(lines[1])).toBe("ef");
  });

  it("shrinks only the first line by the first-line indent", () => {
    // "abcd ab" = 32+4+16 = 52px; line 0 at 72−28.8 = 43.2px fits "abcd" only.
    const lines = pack([text("abcd ab")], 72, { firstLineIndentPx: 28.8 });
    expect(lines).toHaveLength(2);
    expect(lines[0].maxWidthPx).toBeCloseTo(43.2, 5);
    expect(lines[1].maxWidthPx).toBeCloseTo(72, 5);
    expect(textsOf(lines[0]).trimEnd()).toBe("abcd");
    expect(textsOf(lines[1])).toBe("ab");
  });

  it("splits an oversized word character-by-character", () => {
    // A word that cannot fit at all: pretext breaks it mid-word rather than
    // overflowing — Word overflows instead (registered divergence).
    const lines = pack([text("supercalifragilistic")], 40);
    expect(lines.map(textsOf).join("")).toBe("supercalifragilistic");
    expect(lines.length).toBeGreaterThan(1);
  });

  it("ends a line at a hard break", () => {
    const lines = pack([text("ab"), { kind: "break" }, text("cd")], 1000);
    expect(lines).toHaveLength(2);
    expect(textsOf(lines[0])).toBe("ab");
    expect(textsOf(lines[1])).toBe("cd");
  });

  it("gives a horizontal rule its own line on both sides", () => {
    const rule: LayoutInline = {
      kind: "horizontalRule",
      widthPx: 100,
      widthPercent: 50,
      heightPx: 2,
    };
    const lines = pack([text("ab"), rule, text("cd")], 1000);
    expect(lines).toHaveLength(3);
    expect(textsOf(lines[0])).toBe("ab");
    expect(textsOf(lines[1])).toBe("");
    expect(lines[1].items[0].kind).toBe("horizontalRule");
    expect(textsOf(lines[2])).toBe("cd");
  });

  it("gives a default-width rule its fixed Word line box", () => {
    const lines = pack(
      [
        {
          kind: "horizontalRule",
          widthPx: 0,
          widthPercent: 100,
          heightPx: 2,
        },
      ],
      1000,
    );
    expect(lines).toHaveLength(1);
    expect(lines[0].heightPx).toBeCloseTo(80 / 3);
  });

  it("keeps the boundary space on a soft wrap across inlines", () => {
    // "aaaa" = 32px; the trailing inline's leading space misses the fit at
    // the wrap — normal mode would consume it, pre-wrap keeps it at the
    // next line's start: the lines concatenated still read the source text.
    const lines = pack([text("aaaa"), text(" bbbb")], 32.5);
    expect(lines.length).toBeGreaterThan(1);
    expect(textsOf(lines[0])).toBe("aaaa");
    expect(lines.map(textsOf).join("")).toBe("aaaa bbbb");
  });

  it("packs pictures as atoms and wraps them like characters", () => {
    const pic = (size: number): LayoutInline => ({
      kind: "picture",
      widthPx: size,
      heightPx: size,
    });
    const both = pack([pic(60), pic(60)], 130);
    expect(both).toHaveLength(1);
    expect(both[0].heightPx).toBe(60);

    const wrapped = pack([pic(60), pic(60)], 100);
    expect(wrapped).toHaveLength(2);
    expect(wrapped[0].endInlineIndex).toBe(0);
    expect(wrapped[1].endInlineIndex).toBe(1);
  });

  it("floors a picture-only line at the strut", () => {
    const lines = pack([{ kind: "picture", widthPx: 10, heightPx: 10 }], 100, { strutPx: 30 });
    expect(lines[0].heightPx).toBe(30);
  });

  it("counts a picture as the line's natural height", () => {
    // A picture-only line's natural box is the picture itself: the painter's
    // docGrid centering pads (heightPx - naturalPx) / 2, so a text-sized
    // natural would sink the picture by half its height on grid pages.
    const lines = pack([{ kind: "picture", widthPx: 10, heightPx: 40 }], 100);
    expect(lines[0].heightPx).toBe(40);
    expect(lines[0].naturalPx).toBe(40);
  });

  it("keeps a bullet picture from raising the line height", () => {
    const marker = { kind: "picture", widthPx: 30, heightPx: 30, marker: true } as const;
    const lines = pack([text("a"), marker], 100, {
      lineHeight: () => 24,
      strutPx: 24,
    });
    expect(lines[0].heightPx).toBe(24);
    expect(lines[0].items).toContainEqual(expect.objectContaining({ marker: true }));
  });

  it("reduces line width through an active float zone", () => {
    // Full "aaaa bbbb" = 68px; a zone spanning [48, 80) at the first line's
    // top caps the line at its near edge — 48px of text room.
    const lines = pack([text("aaaa bbbb cccc dddd")], 68.5, {
      startY: 0,
      floatZones: [{ widthPx: 32, topPx: -10, bottomPx: 5, x0Px: 48 }],
    });
    expect(lines.length).toBeGreaterThan(1);
    expect(lines[0].maxWidthPx).toBe(48);
  });

  it("shifts a line right of a textAfter float zone", () => {
    // A zone [0, 40) with textAfter: the line starts at 40 with 28px of room.
    const lines = pack([text("aaaa bbbb cccc dddd")], 68.5, {
      startY: 0,
      floatZones: [{ widthPx: 40, topPx: -10, bottomPx: 5, x0Px: 0, textAfter: true }],
    });
    expect(lines.length).toBeGreaterThan(1);
    expect(lines[0].xOffsetPx).toBe(40);
    expect(lines[0].maxWidthPx).toBe(28.5);
  });

  it("mixes text and pictures in one flow", () => {
    const lines = pack([text("ab"), { kind: "picture", widthPx: 16, heightPx: 40 }], 40);
    expect(lines).toHaveLength(1);
    expect(lines[0].items).toHaveLength(2);
    expect(lines[0].heightPx).toBe(40); // picture sizes the line
  });

  it("advances a bare tab to the default 48px grid", () => {
    // "ab" = 16px; the tab jumps to the next 48px slot → text at x=48.
    const lines = pack([text("ab"), { kind: "tab" }, text("cd")], 200);
    expect(lines).toHaveLength(1);
    const items = lines[0].items;
    expect(items[items.length - 1].xPx).toBe(48);
  });

  it("aligns a list body and its wrapped lines at the numbering tab stop", () => {
    const lines = pack(
      [text("1."), { kind: "tab" }, text("alpha bravo charlie delta echo foxtrot golf hotel")],
      100,
      {
        firstLineIndentPx: -24,
        tabStops: [{ positionPx: 0, type: "left" }],
      },
    );
    const bodyPositions = lines.flatMap((line, index) => {
      const body = line.items.find((item) => item.kind === "text" && item.inlineIndex === 2);
      return body?.kind === "text" ? [(index === 0 ? -24 : 0) + body.xPx] : [];
    });
    expect(bodyPositions.length).toBeGreaterThan(1);
    for (const position of bodyPositions) expect(position).toBeCloseTo(bodyPositions[0]!, 5);
  });

  it("right-aligns the run after a right tab stop", () => {
    // "ab" = 16px; a right stop at 100 with 16px following → tab lands at 84.
    const lines = pack([text("ab"), { kind: "tab" }, text("cd")], 200, {
      tabStops: [{ positionPx: 100, type: "right", leader: "dot" }],
    });
    expect(lines).toHaveLength(1);
    const items = lines[0].items;
    expect(items[items.length - 1].xPx).toBe(84);
    expect(items[items.length - 1].xPx + items[items.length - 1].widthPx).toBe(100);
    // The tab item spans [16, 84) and carries the stop's leader.
    expect(items[1]).toMatchObject({ kind: "tab", xPx: 16, widthPx: 68, leader: "dot" });
  });

  it("clamps an out-of-margin right stop to the margin, keeping its right semantics", () => {
    // A stop at 240 in a 200px line: the tab still right-aligns "cd" at the
    // margin (tab ends at 184, "cd" spans [184, 200)) — the clamp moves the
    // position, never the stop's identity (type/leader).
    const lines = pack([text("ab"), { kind: "tab" }, text("cd")], 200, {
      tabStops: [{ positionPx: 240, type: "right", leader: "dot" }],
    });
    expect(lines).toHaveLength(1);
    const items = lines[0].items;
    expect(items[1]).toMatchObject({ kind: "tab", xPx: 16, widthPx: 168, leader: "dot" });
    expect(items[2]).toMatchObject({ kind: "text", text: "cd", xPx: 184 });
    expect(items[2].xPx + items[2].widthPx).toBeCloseTo(200, 5);
  });

  it("continues the same line across a tab group boundary", () => {
    const lines = pack([text("ab"), { kind: "tab" }, text("cd")], 200);
    expect(lines).toHaveLength(1);
    // The tab itself becomes an item (its advance interval) between the two
    // text items — no explicit stop, so it carries no leader.
    expect(lines[0].items.map((i) => (i.kind === "text" ? i.text : i.kind))).toEqual([
      "ab",
      "tab",
      "cd",
    ]);
    expect(lines[0].items[1]).toMatchObject({ kind: "tab", xPx: 16, leader: undefined });
  });

  it("returns no lines for empty inline content", () => {
    expect(pack([], 100)).toHaveLength(0);
  });
});

describe("packLines inter-run spaces", () => {
  it("keeps the inter-run space's advance inside the first run's slice", () => {
    // Pre-wrap pays the run's trailing space inside its own text slice, so
    // the next run starts flush after the paid advance (no collapsed gap) —
    // the spacing survives recoloring either word.
    const lines = pack([text("re-flows "), text("the")], 200);
    expect(lines).toHaveLength(1);
    const texts = lines[0].items.filter(
      (i): i is Extract<LaidOutLineItem, { kind: "text" }> => i.kind === "text",
    );
    expect(texts).toHaveLength(2);
    expect(texts[0].text).toBe("re-flows ");
    expect(texts[1].xPx - (texts[0].xPx + texts[0].widthPx)).toBeCloseTo(0, 5);
  });

  it("keeps a leading-space run's space in its own slice too", () => {
    // The mirror case: the second run OPENS with the space (a selection
    // that started before it) — it rides the run's slice (one caret cell,
    // one mark dot) instead of a collapsed gap.
    const lines = pack([text("re-flows"), text(" the")], 200);
    expect(lines).toHaveLength(1);
    const texts = lines[0].items.filter(
      (i): i is Extract<LaidOutLineItem, { kind: "text" }> => i.kind === "text",
    );
    expect(texts).toHaveLength(2);
    expect(texts[1].text).toBe(" the");
    expect(texts[1].xPx - (texts[0].xPx + texts[0].widthPx)).toBeCloseTo(0, 5);
  });
});

describe("phonetic guide (ruby)", () => {
  // 16px CJK base + 8px annotation: naturals 19.2 + 9.6 (ratio 1.2).
  const rubyBase: LayoutInline = {
    kind: "text",
    text: "甲",
    style: cjk,
    ruby: { text: "jiǎ", alignment: "center", fontSizePx: 8 },
  };

  it("reserves annotation space in the line's natural height", () => {
    const lines = pack([rubyBase], 400);
    expect(lines).toHaveLength(1);
    // base natural (16 × 1.2) + annotation natural (8 × 1.2)
    expect(lines[0].naturalPx).toBeCloseTo(28.8, 5);
    expect(lines[0].heightPx).toBeCloseTo(28.8, 5);
  });

  it("carries the guide with its lift on the whole-text item", () => {
    const lines = pack([rubyBase], 400);
    const texts = lines[0].items.filter(
      (i): i is Extract<LaidOutLineItem, { kind: "text" }> => i.kind === "text",
    );
    expect(texts[0].ruby).toEqual({ text: "jiǎ", alignment: "center", fontSizePx: 8 });
    expect(texts[0].rubyLiftPx).toBeCloseTo(9.6, 5);
  });

  it("annotates neither half when the base splits across lines", () => {
    // "甲乙" = 32px wide; the 24px query forces a split after 甲.
    const lines = pack(
      [{ kind: "text", text: "甲乙", style: cjk, ruby: { text: "jiǎyǐ", fontSizePx: 8 } }],
      24,
    );
    expect(lines.length).toBeGreaterThan(1);
    for (const line of lines) {
      // No half carries the annotation — and no line reserves its space.
      expect(line.naturalPx).toBeCloseTo(19.2, 5);
      for (const item of line.items) {
        if (item.kind === "text") {
          expect(item.ruby).toBeUndefined();
          expect(item.rubyLiftPx).toBeUndefined();
        }
      }
    }
  });
});

describe("two lines in one (combine)", () => {
  // "甲乙丙丁" packs two per row at half the run's size: each row 2 × 8 = 16px
  // wide, the atom 16px — a quarter of the run's natural 64px single line.
  const combined: LayoutInline = {
    kind: "text",
    text: "甲乙丙丁",
    style: cjk,
    combine: { first: "甲乙", second: "丙丁" },
  };

  it("places the atom whole, carrying the split metadata", () => {
    const lines = pack([combined], 400);
    expect(lines).toHaveLength(1);
    const texts = lines[0].items.filter(
      (i): i is Extract<LaidOutLineItem, { kind: "text" }> => i.kind === "text",
    );
    expect(texts[0].text).toBe("甲乙丙丁");
    expect(texts[0].combine).toEqual({ first: "甲乙", second: "丙丁" });
    expect(texts[0].widthPx).toBeCloseTo(16, 5);
  });

  it("never breaks the atom — one line at any width", () => {
    // 20px fits the 16px atom; the unpacked run would wrap into three lines.
    const lines = pack([combined], 20);
    expect(lines).toHaveLength(1);
    expect(lines[0].naturalPx).toBeCloseTo(19.2, 5);
  });

  it("adds the bracket pair's width", () => {
    const lines = pack(
      [
        {
          kind: "text",
          text: "甲乙丙丁",
          style: cjk,
          combine: { first: "甲乙", second: "丙丁", bracket: "round" },
        },
      ],
      400,
    );
    const texts = lines[0].items.filter(
      (i): i is Extract<LaidOutLineItem, { kind: "text" }> => i.kind === "text",
    );
    // 16px rows + the bracket allowance (16 × 0.6).
    expect(texts[0].widthPx).toBeCloseTo(16 + 9.6, 5);
  });
});
