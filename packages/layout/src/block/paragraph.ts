// Paragraph layout — OOXML line-height semantics over the packer's output.
// Ported from the editor's measure.ts (its full feature list is P1's
// acceptance bar), with the PmNode/style-cascade inputs replaced by the
// already-resolved LayoutParagraph projection.
//
// Line-height model (ECMA-376, verified against Word in the measure.ts era):
//  1. spacing.line applies to every paragraph, table cells included: exact →
//     fixed; atLeast → max(natural, spec) — the DOM route pinned atLeast to
//     its spec value as a CSS approximation; the engine does the true max;
//     multiple → factor × single line (the docGrid pitch when a grid is
//     defined, else the font natural).
//  2. No spacing.line + snapToGrid on + a grid pitch:
//     - table cell → max(natural, pitch) (the row's trHeight governs)
//     - CJK line → ceil(natural / pitch) × pitch (chars snap to the grid)
//     - picture-sized line → same ceil (the box spans whole rows; the
//       painter half-leads it — gridPadOf)
//     - Latin line → max(natural, pitch)
//  3. Otherwise → natural.
//
// The ¶-mark strut: an empty paragraph's line (and a picture row's minimum)
// is the paragraph-mark line height — spacing.line first, then the ¶-mark
// size (an absolute height), then the default run's natural metric. The
// empty line takes NO grid pitch (verified vs Word).

import {
  type LayoutBlockContext,
  type LayoutFloatZone,
  type LayoutInline,
  type LayoutLineHeight,
  type LayoutParagraph,
  wrapEffectsOf,
} from "../layout-doc";
import type { LaidOutLine, LaidOutLineItem, LaidOutParagraph } from "../layout-result";
import { packLines, type PackedLine } from "../text/line-break";
import type { TextMeasurer } from "../text/measure";

/** Lay out a paragraph at `width` (its container's content width; indents
 *  shrink the usable width inside). */
export function layoutParagraph(
  para: LayoutParagraph,
  width: number,
  ctx: LayoutBlockContext | undefined,
  measurer: TextMeasurer,
): LaidOutParagraph {
  const spec = para.spacing?.lineHeight;
  const inTable = ctx?.inTable ?? false;
  // Cell lines join the document grid only under the adjustLineHeightInTable
  // compat (CT_Compat: absence leaves cells grid-free — CJK-Word documents
  // carry it, most Western ones don't).
  const pitch =
    para.snapToGrid === false || (inTable && ctx?.adjustLinesInTable !== true)
      ? 0
      : (ctx?.linePitchPx ?? 0);

  // The ¶-mark strut line: spacing wins, then the mark size, then the default
  // run's natural metric (no grid pitch — see the module doc).
  const strutNatural = para.defaultTextStyle ? measurer.naturalOf(para.defaultTextStyle) : 0;
  let strutPx: number;
  if (spec) {
    strutPx = resolveLine(spec, strutNatural, pitch);
  } else {
    strutPx = para.markSizePx ?? strutNatural;
  }

  const usable = Math.max(0, width - (para.indent?.leftPx ?? 0) - (para.indent?.rightPx ?? 0));

  // The anchor paragraph wraps beside its own square floats: paragraph/
  // column anchors are paragraph-relative by definition, so their zones feed
  // the packer in paragraph-relative Y (the flow's — or the table cell's —
  // absolute zones cover every later paragraph); page/margin anchors resolve
  // through ctx.wrapPage with −startY translating flow Y into the local
  // space. The box grows by the anchor's wrap distances first
  // (distL/R/T/B), matching the flow's zone padding. Full-column boxes and
  // topAndBottom clears are bands — the packer cannot skip a mid-paragraph
  // band, so they stay flow-only. Table cells qualify too (Word's
  // layoutInCell): a cell-anchored float wraps the cell's text, and inside a
  // cell `column` IS the cell's column (wrapPage never reaches a cell).
  const selfZones: LayoutFloatZone[] = wrapEffectsOf(
    para.drawings,
    0,
    width,
    inTable,
    ctx?.wrapPage && ctx.startY != null ? { ...ctx.wrapPage, flowZeroPx: -ctx.startY } : undefined,
  ).zones;

  const packed = packLines(para.inline, {
    measurer,
    width: usable,
    firstLineIndentPx: para.indent?.firstLinePx,
    tabStops: para.tabStops,
    defaultTabStopPx: para.defaultTabStopPx,
    strutPx,
    lineHeight: ({ naturalPx }) =>
      spec ? resolveLine(spec, naturalPx, pitch) : snapLine(naturalPx, pitch),
    startY: ctx?.startY,
    // Absolute zones come from whoever stacks the blocks: the flow passes the
    // page's float zones, the table cell stacker accumulates the cell's own
    // (a cell's width is its column — page floats never reach it because the
    // cellCtx starts empty, not because the paragraph drops them here).
    floatZones: ctx?.floatZones,
    selfZones: selfZones.length > 0 ? selfZones : undefined,
  });

  // An empty paragraph still occupies one strut line (the ¶ glyph's). A
  // continuous section's empty terminator is the exception: Word collapses
  // its mark row into the section boundary, so it contributes no height or
  // spacing to the following flow.
  const isCollapsedContinuousEnd = para.inline.length === 0 && para.sectionEnd === "continuous";
  const emptyStrutPx = isCollapsedContinuousEnd ? 0 : strutPx;
  if (packed.length === 0) {
    packed.push({
      items: [],
      endInlineIndex: 0,
      final: true,
      maxWidthPx: usable,
      heightPx: emptyStrutPx,
      naturalPx: strutNatural,
    });
  }
  // A standalone VML rule is Word's rule line plus the following ¶ mark line.
  if (
    para.inline.length > 0 &&
    para.inline.every(
      (item) => item.kind === "horizontalRule" && item.widthPx === 0 && item.widthPercent === 100,
    ) &&
    packed.length > 0
  ) {
    packed.push({
      items: [],
      endInlineIndex: para.inline.length - 1,
      final: true,
      maxWidthPx: usable,
      heightPx: emptyStrutPx,
      naturalPx: strutNatural,
    });
  }

  // w:jc — horizontal alignment, one pass over the packed lines (the layout
  // owns the geometry; the painter places what it is given):
  //  - both/distribute stretch inter-character gaps to the line's content
  //    width. both skips the paragraph's last line and hard-break lines (they
  //    are that logical line's natural end); distribute stretches every line.
  //  - center/right shift the whole line's items by the slack after the
  //    content (trailing whitespace hangs and never counts).
  const justifyGapPx: (number | undefined)[] = packed.map(() => undefined);
  const stretchAll = para.align === "distribute";
  if (para.align === "both" || stretchAll) {
    for (let i = 0; i < packed.length; i++) {
      const line = packed[i];
      if (line.items.length === 0) continue;
      if (!stretchAll && i === packed.length - 1) continue;
      // A hard break ends this line — it is that logical line's last line.
      if (para.inline[line.endInlineIndex]?.kind === "break") continue;
      justifyGapPx[i] = justifyLine(line, para.inline, measurer);
    }
    if (para.align === "both" && para.bidirectional) {
      for (let i = 0; i < packed.length; i++) {
        const line = packed[i];
        if (line.items.length === 0 || justifyGapPx[i] != null) continue;
        const last = line.items[line.items.length - 1];
        const contentEnd = last.xPx + last.widthPx;
        const slack = line.maxWidthPx - contentEnd;
        if (slack <= 0) continue;
        for (const item of line.items) item.xPx += slack;
      }
    }
  } else if (para.align === "center" || para.align === "right") {
    for (const line of packed) {
      const items = line.items;
      if (items.length === 0) continue;
      const last = items[items.length - 1];
      const contentEnd =
        last.xPx +
        last.widthPx -
        Math.max(trailingHang(items, para.inline, measurer), line.hangPx ?? 0);
      const slack = line.maxWidthPx - contentEnd;
      if (slack <= 0) continue;
      const shift = para.align === "center" ? slack / 2 : slack;
      for (const it of items) it.xPx += shift;
    }
  }

  const lines: LaidOutLine[] = [];
  let heightPx = 0;
  // Grid lattice: only the body flow (ctx.onGrid) centers grid-height lines;
  // exact/atLeast spacing overrides the grid's height and with it the centering.
  const gridLine =
    pitch > 0 && ctx?.onGrid === true && spec?.rule !== "exact" && spec?.rule !== "atLeast";
  for (let i = 0; i < packed.length; i++) {
    const line = packed[i];
    lines.push({
      yPx: heightPx,
      heightPx: line.heightPx,
      naturalPx: line.naturalPx,
      textEmPx: line.textEmPx,
      grid: gridLine || undefined,
      spacingRule: spec?.rule,
      pictureFloored: line.pictureFloored,
      advanceScale: line.advanceScale,
      firstLineIndentPx: i === 0 ? para.indent?.firstLinePx : undefined,
      endInlineIndex: line.endInlineIndex,
      final: line.final,
      items: line.items,
      // Carried on every line (not just justified ones) — the wrap width is
      // the selection highlight's right edge (Word highlights to the wrap
      // edge, not the last glyph) and hit-testing's line-end boundary.
      maxWidthPx: line.maxWidthPx,
      justifyGapPx: justifyGapPx[i],
      hangPx: line.hangPx,
      xOffsetPx: line.xOffsetPx,
    });
    heightPx += line.heightPx;
  }

  return {
    kind: "paragraph",
    styleId: para.styleId,
    paragraphNumber: para.paragraphNumber,
    paragraphNumberFull: para.paragraphNumberFull,
    paragraphNumberFullWithoutText: para.paragraphNumberFullWithoutText,
    contextualSpacing: para.contextualSpacing,
    heightPx,
    beforePx: isCollapsedContinuousEnd ? 0 : (para.spacing?.beforePx ?? 0),
    afterPx: isCollapsedContinuousEnd ? 0 : (para.spacing?.afterPx ?? 0),
    lines,
    inline: para.inline,
    align: para.align,
    bidirectional: para.bidirectional,
    keepLines: para.keepLines,
    suppressLineNumbers: para.suppressLineNumbers,
    keepNext: para.keepNext,
    widowControl: para.widowControl,
    borders: para.borders,
    shadingFill: para.shadingFill,
    indent: para.indent,
    drawings: para.drawings,
    markSizePx: para.markSizePx,
    preserveSpaces: true,
    sectionEnd: para.sectionEnd,
  };
}

/** The width of the last text item's trailing whitespace — it hangs past the
 *  line's right edge and never counts toward justification or alignment. */
function trailingHang(
  items: readonly LaidOutLineItem[],
  inline: readonly LayoutInline[],
  measurer: TextMeasurer,
): number {
  const last = items[items.length - 1];
  if (last.kind !== "text") return 0;
  const src = inline[last.inlineIndex];
  if (src?.kind !== "text") return 0;
  const trail = /\s+$/.exec(last.text)?.[0];
  // Measured like the breaker charges it (same whitespace mode): under
  // pre-wrap a line-trailing run keeps every space, and its true advance —
  // not a strut-height stand-in — is what justification must not stretch.
  return trail ? measurer.widthOf(trail, src.style, "pre-wrap") : 0;
}

/** Stretch one wrapped line to its packed width: the slack after the last
 *  item's content (trailing whitespace AND an overflow-punct hang — both
 *  reach past the right edge, both excluded) spread over justify units —
 *  CJK items stretch per inter-grapheme gap (Word's CJK justification),
 *  Latin items per word gap (spaces absorb the slack; letter-spreading
 *  English is the letter-mode tell-tale). Re-spaces every item's x in place
 *  and returns the per-unit stretch (0 when there is nothing to spread). */
function justifyLine(
  line: PackedLine,
  inline: readonly LayoutInline[],
  measurer: TextMeasurer,
): number {
  const items = line.items;
  const last = items[items.length - 1];
  const hang = Math.max(trailingHang(items, inline, measurer), line.hangPx ?? 0);
  const itemUnits = items.map((it) => {
    if (it.kind !== "text") return 1;
    if (CJK_ITEM.test(it.text)) {
      let points = 0;
      for (const _ of it.text) points++;
      return points - 1;
    }
    const indices = leaferWordIndices(it.text);
    return indices[indices.length - 1] ?? 0;
  });
  let units = 0;
  for (const u of itemUnits) units += Math.max(u, 0);
  const delta =
    units > 0 ? Math.max(0, line.maxWidthPx - (last.xPx + last.widthPx - hang)) / units : 0;
  if (delta === 0) return 0;
  let before = 0;
  items.forEach((it, i) => {
    it.xPx += delta * before;
    before += itemUnits[i]!;
  });
  return delta;
}

/** Items stretch per grapheme when they hold any CJK glyph (the painter's
 *  "both-letter" trigger — painter and caret map consume this same test). */
const CJK_ITEM = /[一-鿿぀-ヿ가-힯]/;

/** Whether a text item justifies per grapheme (any CJK glyph) rather than
 *  per word gap — Leafer's both-letter vs both-justify choice, shared by
 *  the painter's textAlign and the caret map's boundary distribution. */
export function justifyPerGrapheme(text: string): boolean {
  return CJK_ITEM.test(text);
}

/** Leafer's word split (its justify denominator): a space or one of its
 *  break chars, or a CJK glyph, stands alone as one word; other runs
 *  coalesce. Maps each grapheme to its word index — the count is the last
 *  index + 1, and a grapheme's justify shift is its index × the per-gap
 *  stretch (the painter's "both-justify" Text applies exactly this). */
export function leaferWordIndices(text: string): number[] {
  const indices: number[] = [];
  let word = -1;
  let inRun = false;
  for (const ch of text) {
    if (ch === " " || LEAFER_BREAK_CHARS.has(ch) || CJK_ITEM.test(ch)) {
      word++;
      inRun = false;
    } else {
      if (!inRun) word++;
      inRun = true;
    }
    indices.push(word);
  }
  return indices;
}

const LEAFER_BREAK_CHARS = new Set(["-", "—", "／", "～", "｜", "┆", "·"]);

/** A spacing.line spec against a line's natural height. On a grid, a body CJK
 *  line's spec'd height never falls below the line's natural height and snaps
 *  up to whole rows; a cell line (w:adjustLineHeightInTable, on in every
 *  CJK-Word document) adds grid pitch only as far as the line's own natural
 *  height demands — the multiple's demand is factor × pitch, and the natural
 *  height snaps up to whole rows *before* the comparison. Corpus-verified
 *  (honor table, 340-twip grid): the 14pt header cell (natural 24.2px >
 *  pitch 22.7px) takes 2 rows (45.3px) while every 12pt/10.5pt row stays at
 *  1.5 × pitch (34px); shrinking the header run to 12pt moves its bottom
 *  border from y215 to y204 (= 1.5 × pitch), confirming natural — not factor
 *  — drives the snap. */

/** Round a height up to whole grid rows — the lattice snap every on-grid
 *  branch applies (a CJK/picture/cell line always spans whole rows). */
function snapUpToPitch(px: number, pitch: number): number {
  return Math.ceil(px / pitch) * pitch;
}

function resolveLine(spec: LayoutLineHeight, naturalPx: number, pitch: number): number {
  if (spec.rule === "exact") return spec.px;
  if (spec.rule === "atLeast") return Math.max(naturalPx, spec.px);
  // multiple: 240ths of a single line — the grid pitch when defined, else the
  // font natural (verified vs Word). On a grid every line takes the larger of
  // the multiple's demand (factor × pitch) and its own natural height snapped
  // up to whole rows — body CJK, Latin, cell and picture lines alike.
  // Word-COM verified: an 11pt body line stays at factor × pitch (18.04pt on a
  // 15.6pt grid, never snapped to the lattice) while a 24pt heading line spans
  // 2 rows (31.2pt).
  if (pitch > 0) return Math.max(spec.factor * pitch, snapUpToPitch(naturalPx, pitch));
  return spec.factor * naturalPx;
}

/** No spacing.line: snap the natural height to the document grid. */
function snapLine(naturalPx: number, pitch: number): number {
  if (pitch <= 0) return naturalPx;
  return snapUpToPitch(naturalPx, pitch);
}
