// @vitest-environment node
import { Document, InlinePassthrough, Paragraph } from "@docen/docx";
import { Editor, Node as TextNode, type Editor as EditorType } from "@docen/docx/core";
import type { FlowPage } from "@docen/layout";
import { describe, expect, it, vi } from "vitest";

// CaretMap grabs a 2d canvas at module load for per-grapheme measurements;
// node has neither — stub the document BEFORE the dynamic import with a
// deterministic 10px-per-grapheme font so boundary lattices are exact.
const fakeCtx = {
  set font(_v: string) {},
  measureText: (text: string) => ({ width: text.length * 10 }),
} as unknown as CanvasRenderingContext2D;
vi.stubGlobal("document", {
  createElement: (tag: string) => (tag === "canvas" ? { getContext: () => fakeCtx } : {}),
} as unknown as Document);

const { CaretMap, collectPageParas } = await import("./caret-map");

// Tiptap's schema needs the plain text node (same trick as the TOC spec).
const Text = TextNode.create({ name: "text", group: "inline" });
const MathAtom = TextNode.create({
  name: "inlinePassthrough",
  group: "inline",
  inline: true,
  atom: true,
  addAttributes() {
    return { data: { default: "" } };
  },
});

const buildDoc = (texts: string[]): { editor: EditorType; doc: EditorType["state"]["doc"] } => {
  const editor = new Editor({
    element: null,
    extensions: [Document, Paragraph, Text],
    content: {
      type: "doc",
      content: texts.map((text) => ({
        type: "paragraph",
        content: text ? [{ type: "text", text }] : undefined,
      })),
    },
  });
  return { editor, doc: editor.state.doc };
};

const buildMathDoc = (): EditorType["state"]["doc"] => {
  const editor = new Editor({
    element: null,
    extensions: [Document, Paragraph, Text, MathAtom],
    content: {
      type: "doc",
      content: [{ type: "paragraph", content: [{ type: "inlinePassthrough" }] }],
    },
  });
  return editor.state.doc;
};

interface FakeLine {
  text: string;
  xPx: number;
  yPx: number;
  maxWidthPx?: number;
  justifyGapPx?: number;
}

/** A laid paragraph whose items split the text across the given lines
 *  (10px/grapheme widths, matching the measurement stub). */
const fakePara = (
  lines: FakeLine[],
  align?: "left" | "center" | "right" | "both" | "distribute",
): Record<string, unknown> => {
  const text = lines.map((l) => l.text).join("");
  return {
    kind: "paragraph",
    align,
    heightPx: lines.length * 20,
    beforePx: 0,
    afterPx: 0,
    inline: [{ kind: "text", text, style: { sizePx: 16, family: "Test" } }],
    lines: lines.map((l) => ({
      yPx: l.yPx,
      heightPx: 20,
      naturalPx: 16,
      items: l.text
        ? [{ kind: "text", text: l.text, xPx: l.xPx, widthPx: l.text.length * 10, inlineIndex: 0 }]
        : [],
      maxWidthPx: l.maxWidthPx,
      justifyGapPx: l.justifyGapPx,
      hangPx: undefined,
    })),
  };
};

const pageOf = (blocks: Record<string, unknown>[]): FlowPage[] =>
  [{ items: blocks.map((block, i) => ({ yPx: i * 50, block })) }] as unknown as FlowPage[];

describe("collectPageParas", () => {
  it("returns the laid paragraph objects themselves in paint order", () => {
    // The stage relinks a clean page's drawing hit boxes by paragraph
    // IDENTITY (box.para === old[k]) — the walk must hand back the very
    // blocks the painter recorded hosts against, not positional wrappers,
    // or every relink silently pairs nothing and drawings on untouched
    // pages stop being selectable after one edit elsewhere.
    const a = fakePara([{ text: "a", xPx: 0, yPx: 0, maxWidthPx: 100 }]);
    const b = fakePara([{ text: "b", xPx: 0, yPx: 0, maxWidthPx: 100 }]);
    const nested = fakePara([{ text: "n", xPx: 0, yPx: 0, maxWidthPx: 100 }]);
    const group = { kind: "group", children: [{ yPx: 0, block: nested }] };
    const pages = pageOf([a, group, b]);
    const paras = collectPageParas(pages[0]!);
    expect(paras).toHaveLength(3);
    expect(paras[0]).toBe(a);
    expect(paras[1]).toBe(nested);
    expect(paras[2]).toBe(b);
  });
});

describe("CaretMap click boundaries", () => {
  it("pairs each boundary x with its own doc position (click a full character off)", () => {
    // "abcd" at 10px/grapheme: boundaries at x=0/10/20/30/40. A click at x=15
    // is equidistant from boundaries 1 and 2 and must resolve to 1 — the old
    // pairing handed boundary 1's x to position 2, landing every click one
    // character right.
    const { doc } = buildDoc(["abcd"]);
    const map = new CaretMap(
      pageOf([fakePara([{ text: "abcd", xPx: 0, yPx: 0, maxWidthPx: 100 }])]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    expect(map.valid).toBe(true);
    // Paragraph innerPos = 1 (doc > paragraph > text).
    expect(map.posAtPoint(0, 15, 5)).toBe(2);
    expect(map.posAtPoint(0, 5, 5)).toBe(1);
    expect(map.posAtPoint(0, 25, 5)).toBe(3);
    // Past the last glyph → the line-end boundary (Word's line-end click).
    expect(map.posAtPoint(0, 35, 5)).toBe(4);
    expect(map.posAtPoint(0, 38, 5)).toBe(5);
  });

  it("renders the caret at the clicked boundary, not one past it", () => {
    const { doc } = buildDoc(["abcd"]);
    const map = new CaretMap(
      pageOf([fakePara([{ text: "abcd", xPx: 0, yPx: 0, maxWidthPx: 100 }])]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    // Click at x=15 → position 2 → the caret draws at boundary 1's x (10),
    // within half a glyph of the click.
    expect(map.posAtPoint(0, 15, 5)).toBe(2);
    expect(map.caretRect(2)?.xPx).toBe(10);
    // The line-end position (5 = innerPos + 4 glyphs) draws at the line's
    // right edge (the advance sum), not the last glyph's left edge.
    expect(map.caretRect(5)?.xPx).toBe(40);
  });
});

describe("CaretMap formula boundaries", () => {
  it("maps a tracked MathInput cursor to the painted glyph", () => {
    const doc = buildMathDoc();
    const math = {
      equations: [[{ text: "abc" }]],
    };
    const page = pageOf([
      {
        kind: "paragraph",
        heightPx: 24,
        beforePx: 0,
        afterPx: 0,
        inline: [
          {
            kind: "math",
            math,
            label: "abc",
            widthPx: 40,
            heightPx: 20,
            parts: [
              {
                text: "abc",
                sourcePath: [0, "text"],
                equationIndex: 0,
                xPx: 0,
                yPx: 0,
                fontSizePx: 16,
              },
            ],
          },
        ],
        lines: [
          {
            yPx: 0,
            heightPx: 24,
            naturalPx: 20,
            items: [
              {
                kind: "math",
                inlineIndex: 0,
                xPx: 10,
                widthPx: 40,
                heightPx: 20,
                label: "abc",
                parts: [
                  {
                    text: "abc",
                    sourcePath: [0, "text"],
                    equationIndex: 0,
                    xPx: 0,
                    yPx: 0,
                    fontSizePx: 16,
                  },
                ],
              },
            ],
            maxWidthPx: 100,
            hangPx: undefined,
          },
        ],
      },
    ]);
    const map = new CaretMap(page as never, doc, () => ({ contentLeftPx: 0, contentTopPx: 0 }));

    expect(map.mathCaretRect(1, { equationIndex: 0, path: [0, "text"], offset: 2 })).toMatchObject({
      xPx: 30,
      heightPx: 20,
    });
  });
});

describe("CaretMap trimmed-space boundaries", () => {
  // "ab cd": pretext trims the inter-word space into the gap between the
  // items (ab@0..20, cd@30..50) — the character itself stays in the PM text,
  // so the collapsed-char space must count it back in.
  const gappedPara = (text: string, cdX: number): Record<string, unknown> => ({
    kind: "paragraph",
    heightPx: 20,
    beforePx: 0,
    afterPx: 0,
    inline: [{ kind: "text", text, style: { sizePx: 16, family: "Test" } }],
    lines: [
      {
        yPx: 0,
        heightPx: 20,
        naturalPx: 16,
        items: [
          { kind: "text", text: "ab", xPx: 0, widthPx: 20, inlineIndex: 0 },
          { kind: "text", text: "cd", xPx: cdX, widthPx: 20, inlineIndex: 0 },
        ],
        maxWidthPx: 100,
      },
    ],
  });

  it("counts trimmed gap characters so positions match the PM text", () => {
    // Before: the collapsed space held 4 chars, so the line-end click mapped
    // to innerPos+4 — one char short of the paragraph's real end (5 chars).
    const { doc } = buildDoc(["ab cd"]);
    const map = new CaretMap(pageOf([gappedPara("ab cd", 30)]) as never, doc, () => ({
      contentLeftPx: 0,
      contentTopPx: 0,
    }));
    // Past the last glyph → the paragraph's true end (innerPos 1 + 5 chars).
    expect(map.posAtPoint(0, 48, 5)).toBe(6);
    // Inside the gap → the space character's own boundaries.
    expect(map.posAtPoint(0, 22, 5)).toBe(3);
    expect(map.caretRect(3)?.xPx).toBe(20); // the space's left edge (ab's end)
    expect(map.caretRect(4)?.xPx).toBe(30); // its right edge = cd's start
    expect(map.caretRect(6)?.xPx).toBe(50); // the line's advance sum
  });

  it("splits a multi-space gap's boundaries evenly across the gap", () => {
    // "ab  cd": two trimmed spaces share the 20px gap — the caret boundaries
    // sit at 20 / 30 inside it, the same split the space dots center in.
    const { doc } = buildDoc(["ab  cd"]);
    const map = new CaretMap(pageOf([gappedPara("ab  cd", 40)]) as never, doc, () => ({
      contentLeftPx: 0,
      contentTopPx: 0,
    }));
    expect(map.caretRect(3)?.xPx).toBe(20); // first space's left edge
    expect(map.caretRect(4)?.xPx).toBe(30); // between the two spaces
    expect(map.caretRect(5)?.xPx).toBe(40); // cd's start
    // The paragraph's real end: innerPos 1 + 6 chars.
    expect(map.posAtPoint(0, 58, 5)).toBe(7);
  });
});

describe("CaretMap continuous-section segments", () => {
  it("limits column recovery to the clicked vertical band", () => {
    const { doc } = buildDoc(["ab", "cd", "ef"]);
    const top = fakePara([{ text: "ab", xPx: 0, yPx: 0, maxWidthPx: 100 }]);
    const left = fakePara([{ text: "cd", xPx: 0, yPx: 0, maxWidthPx: 100 }]);
    const right = fakePara([{ text: "ef", xPx: 150, yPx: 0, maxWidthPx: 100 }]);
    const page = {
      items: [
        { yPx: 0, block: top },
        { yPx: 40, block: left },
        { yPx: 40, block: right },
      ],
      segments: [
        { section: 0, topPx: 0, bottomPx: 20, startItem: 0, endItemExclusive: 1 },
        {
          section: 1,
          topPx: 40,
          bottomPx: 60,
          startItem: 1,
          endItemExclusive: 3,
          contentLeftPx: 40,
        },
      ],
    };
    const map = new CaretMap([page] as never, doc, () => ({
      contentLeftPx: 0,
      contentTopPx: 0,
    }));
    expect(map.caretRect(5)?.xPx).toBe(40);
    expect(map.posAtPoint(0, 55, 45)).toBe(6);
    expect(map.posAtPoint(0, 205, 45)).toBe(10);
  });
});

describe("CaretMap preserved-space boundaries", () => {
  // Pre-wrap layout: the spaces ride INSIDE the item text as real glyphs
  // (each with its own advance), so the collapsed-gap walk finds no gap to
  // hand out — the character lattice comes straight off the per-grapheme
  // placement, one caret boundary per space.
  it("gives every preserved space its own caret boundary", () => {
    // "a  b" at 10px/grapheme: a@0..10, sp@10..20, sp@20..30, b@30..40.
    const { doc } = buildDoc(["a  b"]);
    const map = new CaretMap(
      pageOf([fakePara([{ text: "a  b", xPx: 0, yPx: 0, maxWidthPx: 100 }])]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    expect(map.valid).toBe(true);
    expect(map.caretRect(2)?.xPx).toBe(10); // after "a" = space 1's left edge
    expect(map.caretRect(3)?.xPx).toBe(20); // between the two spaces
    expect(map.caretRect(4)?.xPx).toBe(30); // space 2's right edge = "b"
    expect(map.caretRect(5)?.xPx).toBe(40); // the line's advance sum
    // A click inside either space lands on ITS OWN left boundary.
    expect(map.posAtPoint(0, 15, 5)).toBe(2);
    expect(map.posAtPoint(0, 25, 5)).toBe(3);
  });

  it("keeps the lattice exact across a run boundary too", () => {
    // The space run opens the second laid slice ("a" + "  b"): the gap walk
    // mis-aligns there (it skips the leading spaces before matching), and
    // its fallback — charging item.text.length alone — is already the exact
    // character count under pre-wrap.
    const { doc } = buildDoc(["a  b"]);
    const para = {
      kind: "paragraph",
      heightPx: 20,
      beforePx: 0,
      afterPx: 0,
      inline: [{ kind: "text", text: "a  b", style: { sizePx: 16, family: "Test" } }],
      lines: [
        {
          yPx: 0,
          heightPx: 20,
          naturalPx: 16,
          items: [
            { kind: "text", text: "a", xPx: 0, widthPx: 10, inlineIndex: 0 },
            { kind: "text", text: "  b", xPx: 30, widthPx: 30, inlineIndex: 0 },
          ],
          maxWidthPx: 100,
        },
      ],
    };
    const map = new CaretMap(pageOf([para]) as never, doc, () => ({
      contentLeftPx: 0,
      contentTopPx: 0,
    }));
    expect(map.caretRect(2)?.xPx).toBe(10); // "a" end = space 1's left edge
    expect(map.caretRect(3)?.xPx).toBe(40); // space 1's right = space 2's left
    expect(map.caretRect(4)?.xPx).toBe(50); // "b" start
    // A click inside space 2 lands on its own left boundary.
    expect(map.posAtPoint(0, 45, 5)).toBe(3);
  });

  it("stretches the selection through the spaces at their true advances", () => {
    const { doc } = buildDoc(["a  b"]);
    const map = new CaretMap(
      pageOf([fakePara([{ text: "a  b", xPx: 0, yPx: 0, maxWidthPx: 100 }])]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    const rects = map.selectionRects(0, doc.content.size);
    // Every glyph crossed — spaces included — pays its own advance (40px),
    // not a gap reconstruction; the document's last line stops at text.
    expect(rects[0]).toMatchObject({ xPx: 0, widthPx: 40 });
  });
});

describe("CaretMap column boxes", () => {
  it("picks the column under the click whatever order its lines were laid in", () => {
    // A table row continued from the previous page: the page opens with the
    // right cell's lines (x 100-300), then the next row's left cell (x 0-80)
    // and right cell. Clicks in the right column must stay in it.
    const { doc } = buildDoc(["continued", "label", "short"]);
    const cell = (text: string, xPx: number, yPx: number, maxWidthPx: number) => ({
      xPx,
      yPx,
      block: fakePara([{ text, xPx: 0, yPx: 0, maxWidthPx }]),
    });
    const pages = [
      {
        items: [
          cell("continued", 100, 0, 200),
          cell("label", 0, 50, 80),
          cell("short", 100, 50, 200),
        ],
      },
    ];
    const map = new CaretMap(pages as never, doc, () => ({ contentLeftPx: 0, contentTopPx: 0 }));
    // "continued" = 1..10, "label" = 12..17, "short" = 19..24.
    expect(map.posAtPoint(0, 151, 5)).toBe(6);
    expect(map.posAtPoint(0, 151, 55)).toBe(24);
    expect(map.posAtPoint(0, 21, 55)).toBe(14);
  });
});

describe("CaretMap selection rectangles", () => {
  it("stretches fully crossed lines to the wrap edge; the last line stops at text", () => {
    const { doc } = buildDoc(["ab", "cde"]);
    const map = new CaretMap(
      pageOf([
        fakePara([{ text: "ab", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        fakePara([{ text: "cde", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
      ]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    const rects = map.selectionRects(0, doc.content.size);
    // Paragraph 1's line: selected past its end (the selection continues into
    // paragraph 2) → the highlight runs to the wrap edge (100), not "ab" (20).
    expect(rects[0]).toMatchObject({ xPx: 0, widthPx: 100 });
    // The document's last line stops at the last glyph (30) — there is no
    // content after it to stretch to.
    expect(rects[1]).toMatchObject({ xPx: 0, widthPx: 30 });
  });

  it("keeps multi-line highlights contiguous with line-box heights", () => {
    const { doc } = buildDoc(["abc"]);
    // One paragraph wrapped into two lines ("ab" / "c", 20px tall each).
    const map = new CaretMap(
      pageOf([
        fakePara([
          { text: "ab", xPx: 0, yPx: 0, maxWidthPx: 100 },
          { text: "c", xPx: 0, yPx: 20, maxWidthPx: 100 },
        ]),
      ]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    const rects = map.selectionRects(0, doc.content.size);
    expect(rects).toHaveLength(2);
    expect(rects[0]).toMatchObject({ yPx: 0, heightPx: 20 });
    expect(rects[1]).toMatchObject({ yPx: 20, heightPx: 20 });
  });

  it("highlights the paragraph gap once the next paragraph is selected too", () => {
    const { doc } = buildDoc(["ab", "cde"]);
    // Paragraph 2's block sits 50px down (fakePara page items step 50): the
    // gap between the paragraphs belongs to a whole-document selection.
    const map = new CaretMap(
      pageOf([
        fakePara([{ text: "ab", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        fakePara([{ text: "cde", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
      ]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    const rects = map.selectionRects(0, doc.content.size);
    // Paragraph 1's rect bottom reaches paragraph 2's line top (page-local 50).
    expect(rects[0]?.heightPx).toBe(50);
    // Selecting paragraph 1 alone stops at its own line box.
    const solo = map.selectionRects(0, 3);
    expect(solo[0]?.heightPx).toBe(20);
  });

  it("shows an empty paragraph as a caret-width block", () => {
    const { doc } = buildDoc(["ab", ""]);
    const map = new CaretMap(
      pageOf([
        fakePara([{ text: "ab", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        fakePara([{ text: "", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
      ]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    const rects = map.selectionRects(0, doc.content.size);
    expect(rects).toHaveLength(2);
    expect(rects[1]).toMatchObject({ xPx: 0, widthPx: 8, heightPx: 20 });
  });

  it("stops a paragraph's last line at the last glyph, stretching only on the paragraph mark", () => {
    const { doc } = buildDoc(["abcd", "efgh"]);
    const map = new CaretMap(
      pageOf([
        fakePara([{ text: "abcd", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        fakePara([{ text: "efgh", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
      ]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    // Selecting to the first paragraph's final glyph (Shift+End on its only
    // line) stops at that glyph — Word doesn't stretch the final line.
    const [tail] = map.selectionRects(1, 5);
    expect(tail?.widthPx).toBe(40);
    // Crossing into paragraph 2 (the paragraph mark joins the range) does.
    const [crossed] = map.selectionRects(1, 7);
    expect(crossed?.widthPx).toBe(100);
  });

  it("highlights a render-only line across its full width (TOC entry)", () => {
    // A TOC entry paints from its cached options while the PM paragraph stays
    // empty: the zip pairs them as-is, so no PM position maps into the line.
    // The selection crossing the paragraph must still highlight the line the
    // reader sees — not drop it (the old char-intersection test did).
    const { doc } = buildDoc(["ab", ""]);
    const map = new CaretMap(
      pageOf([
        fakePara([{ text: "ab", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        fakePara([{ text: "一、示例条目", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
      ]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    const rects = map.selectionRects(0, doc.content.size);
    expect(rects).toHaveLength(2);
    expect(rects[1]).toMatchObject({ xPx: 0, yPx: 50, widthPx: 100, heightPx: 20 });
  });
});

describe("CaretMap tolerant zip", () => {
  it("stays valid and keeps later positions correct across unlaid PM textblocks", () => {
    // A floating table's cells paint in the scene without flow items: the PM
    // doc carries their paragraphs but the layout never lays them. The zip
    // must skip them unmapped instead of invalidating the whole map (every
    // click dead) — paragraphs after the gap still pair with their own text.
    const { doc } = buildDoc(["aaa", "bbb", "ccc", "ddd"]);
    const map = new CaretMap(
      pageOf([
        fakePara([{ text: "aaa", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        fakePara([{ text: "ddd", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
      ]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    expect(map.valid).toBe(true);
    // "aaa" pairs with the first paragraph, "ddd" with the last — not
    // shifted onto the unlaid cells (inner positions 1 and 16).
    expect(map.posAtPoint(0, 5, 5)).toBe(1); // aaa's start
    expect(map.posAtPoint(0, 5, 55)).toBe(16); // ddd's start
    expect(map.caretRect(1)?.yPx).toBe(0);
    expect(map.caretRect(16)?.yPx).toBe(50);
  });

  it("stays valid when the layout emits render-only paragraphs the PM lacks", () => {
    // A repeated table header row renders on every continuation page but is
    // one PM row: the duplicated header block pairs with nothing. The zip
    // skips it once the NEXT laid block's text matches the current textblock.
    const { doc } = buildDoc(["aaa", "bbb"]);
    const map = new CaretMap(
      pageOf([
        fakePara([{ text: "aaa", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        fakePara([{ text: "bbb", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        // Render-only repeat of the header on the next page.
        fakePara([{ text: "aaa", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
      ]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    expect(map.valid).toBe(true);
    expect(map.caretRect(1)?.yPx).toBe(0);
    expect(map.caretRect(6)?.yPx).toBe(50);
  });

  it("pairs same-position text drift positionally (a TOC laid from cached text)", () => {
    // A TOC's PM field-content paragraphs hold no text; the laid entries render
    // their cached option text at the same positions. Text differs at every
    // pair, no resync fires, and the positional pairing keeps the map valid.
    const { doc } = buildDoc(["title", "", ""]);
    const map = new CaretMap(
      pageOf([
        fakePara([{ text: "title", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        fakePara([{ text: "cached entry one", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        fakePara([{ text: "cached entry two", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
      ]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    expect(map.valid).toBe(true);
    expect(map.caretRect(1)?.yPx).toBe(0);
    expect(map.caretRect(8)?.yPx).toBe(50);
    expect(map.caretRect(10)?.yPx).toBe(100);
  });

  it("resyncs after a render-only run longer than the blank-paragraph supply", () => {
    // A multi-entry TOC lays N paragraphs over one empty field paragraph: the
    // first entry pair-as-is's onto the blank, the remaining entries meet the
    // REAL body heading as `there` and must skip ahead (laid-side anchor) to
    // the heading's laid block — not pair onto the heading and shift every
    // later paragraph by one.
    const { editor: _editor, doc } = buildDoc(["", "heading", "body"]);
    const map = new CaretMap(
      pageOf([
        fakePara([{ text: "heading1", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        fakePara([{ text: "entry2", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        fakePara([{ text: "heading", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        fakePara([{ text: "body", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
      ]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    expect(map.valid).toBe(true);
    // The heading's laid line (y=100) maps the heading's own PM position
    // (doc: blank 0-2, heading 2-11 → its inner start is 3).
    expect(map.posAtPoint(0, 5, 105)).toBe(3);
    expect(map.caretRect(3)?.yPx).toBe(100);
    // The paragraph after it stays aligned too (inner start 12).
    expect(map.posAtPoint(0, 5, 155)).toBe(12);
    expect(map.caretRect(12)?.yPx).toBe(150);
  });
  it("resyncs past a repeated header row near the end of the document", () => {
    // A table whose header row repeats on the next page, with only one row
    // after it. The header copy's text lays twice, so the gap scan looks 6
    // textblocks ahead, past the last one.
    const { doc } = buildDoc(["Item", "Qty", "Row 1", "1", "Row 2", "2"]);
    const cell = (text: string) => fakePara([{ text, xPx: 0, yPx: 0, maxWidthPx: 100 }]);
    const map = new CaretMap(
      pageOf([
        cell("Item"),
        cell("Qty"),
        cell("Row 1"),
        cell("1"),
        // The header row again on the next page.
        cell("Item"),
        cell("Qty"),
        cell("Row 2"),
        cell("2"),
      ]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    expect(map.valid).toBe(true);
    // "Row 2" (inner start 22) and "2" (29) pair with their own laid blocks.
    expect(map.caretRect(22)?.yPx).toBe(300);
    expect(map.caretRect(29)?.yPx).toBe(350);
  });
});

describe("CaretMap vertical stepping", () => {
  it("steps within the same paragraph and across paragraph boundaries", () => {
    const { doc } = buildDoc(["hello", "world"]);
    const map = new CaretMap(
      pageOf([
        fakePara([{ text: "hello", xPx: 0, yPx: 0, maxWidthPx: 100 }]),
        fakePara([{ text: "world", xPx: 0, yPx: 50, maxWidthPx: 100 }]),
      ]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    // In doc:
    // para 1: pos 1 ("h") to pos 6
    // para 2: pos 8 ("w") to pos 13
    // posVertical from pos 2 ('e') downwards: crosses to para 2 at same col ('o' -> pos 9)
    const down = map.posVertical(2, 1);
    expect(down).toBe(9);
    // posVertical from pos 9 ('o') upwards: crosses back to para 1 at pos 2 ('e')
    const up = map.posVertical(9, -1);
    expect(up).toBe(2);
  });

  it("keeps the visual x goal when the next line starts at another x", () => {
    const { doc } = buildDoc(["abcdef"]);
    const map = new CaretMap(
      pageOf([
        fakePara([
          { text: "abc", xPx: 0, yPx: 0, maxWidthPx: 100 },
          { text: "def", xPx: 30, yPx: 20, maxWidthPx: 100 },
        ]),
      ]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );

    // The caret after "ab" is at x=20. Keeping its character column would
    // land after "de" on the indented line; the visual x goal belongs before
    // the first glyph there.
    expect(map.posVertical(3, 1)).toBe(6);
    expect(map.posVertical(3, 1, 20)).toBe(4);
  });
});

describe("CaretMap empty paragraph alignment", () => {
  it("centers caret on empty center-aligned paragraph", () => {
    const { doc } = buildDoc([""]);
    const map = new CaretMap(
      pageOf([fakePara([{ text: "", xPx: 0, yPx: 0, maxWidthPx: 200 }], "center")]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    expect(map.valid).toBe(true);
    // xPx = line.xPx (0) + slack / 2 (100) = 100
    expect(map.caretRect(1)?.xPx).toBe(100);
  });

  it("right-aligns caret on empty right-aligned paragraph", () => {
    const { doc } = buildDoc([""]);
    const map = new CaretMap(
      pageOf([fakePara([{ text: "", xPx: 0, yPx: 0, maxWidthPx: 200 }], "right")]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    expect(map.valid).toBe(true);
    // xPx = line.xPx (0) + slack (200) = 200
    expect(map.caretRect(1)?.xPx).toBe(200);
  });

  it("hits pos across full width of empty aligned paragraph", () => {
    const { doc } = buildDoc([""]);
    const map = new CaretMap(
      pageOf([fakePara([{ text: "", xPx: 0, yPx: 0, maxWidthPx: 200 }], "center")]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    // Point inside line width [0, 200] should resolve to the empty paragraph pos
    expect(map.posAtPoint(0, 100, 5)).toBe(1);
    expect(map.posAtPoint(0, 180, 5)).toBe(1);
  });

  it("positions selection stub at center/right for empty paragraphs", () => {
    const { doc } = buildDoc([""]);
    const mapCenter = new CaretMap(
      pageOf([fakePara([{ text: "", xPx: 0, yPx: 0, maxWidthPx: 200 }], "center")]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    const centerRects = mapCenter.selectionRects(1, 1);
    expect(centerRects).toHaveLength(1);
    expect(centerRects[0]?.xPx).toBe(100);

    const mapRight = new CaretMap(
      pageOf([fakePara([{ text: "", xPx: 0, yPx: 0, maxWidthPx: 200 }], "right")]) as never,
      doc,
      () => ({ contentLeftPx: 0, contentTopPx: 0 }),
    );
    const rightRects = mapRight.selectionRects(1, 1);
    expect(rightRects).toHaveLength(1);
    expect(rightRects[0]?.xPx).toBe(200);
  });
});

describe("CaretMap zero-width markers", () => {
  it("gives bookmark, comment and proofing markers no caret slot", () => {
    // The projection lays no box for these markers, so the laid line is just
    // "abcd". Counting the marker as a boxed slot drew the caret one
    // character late after it.
    const markers = [
      { bookmarkStart: { id: 1, name: "b" } },
      { commentReference: 1, properties: { style: "CommentReference" } },
      { proofErr: "spellStart" },
      { lastRenderedPageBreak: true },
    ];
    for (const marker of markers) {
      const editor = new Editor({
        element: null,
        extensions: [Document, Paragraph, Text, InlinePassthrough],
        content: {
          type: "doc",
          content: [
            {
              type: "paragraph",
              content: [
                { type: "text", text: "ab" },
                { type: "inlinePassthrough", attrs: { data: JSON.stringify(marker) } },
                { type: "text", text: "cd" },
              ],
            },
          ],
        },
      });
      const map = new CaretMap(
        pageOf([fakePara([{ text: "abcd", xPx: 0, yPx: 0, maxWidthPx: 100 }])]) as never,
        editor.state.doc,
        () => ({ contentLeftPx: 0, contentTopPx: 0 }),
      );
      // "ab" = 1..3, the marker = 3..4, "cd" = 4..6.
      expect(map.caretRect(5)?.xPx).toBe(30);
      expect(map.caretRect(6)?.xPx).toBe(40);
      expect(map.posAtPoint(0, 32, 5)).toBe(5);
      editor.destroy();
    }
  });
});
