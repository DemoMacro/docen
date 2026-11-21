// Run analysis — script itemization and line-box metrics. Width measurement
// itself lives inside pretext (canvas measureText, the engine that paints);
// what this module adds on top is the OOXML script-slot split: a mixed
// Latin/CJK run is itemized by code point into script segments, each carrying
// its slot's family, so one run's Latin and CJK halves measure (and paint)
// with ascii/eastAsia respectively.

import { measureNaturalWidth, prepareWithSegments, type PrepareOptions } from "@docen/pretext";

import { isCjkCodeUnit, isCjkText, type FontMetrics, type FontSlots } from "../font";
import { WORD_FONT_METRICS } from "../font-metrics-data";
import type { LayoutTextStyle } from "../layout-doc";

/** One same-script stretch of a run. */
export interface ScriptSegment {
  text: string;
  isCjk: boolean;
}

export interface AnalyzedText {
  /** Script segments, in order — concatenating their texts reproduces the run. */
  readonly segments: ScriptSegment[];
  /** Whether any code point itemized to the CJK script (docGrid snapping). */
  readonly hasCjk: boolean;
  /** The run's natural line height: max over its script segments of
   *  face.normalRatio × sizePx (a line box is as tall as its tallest font). */
  readonly naturalPx: number;
}

const CACHE_LIMIT = 4000;

/** The raised/lowered run's size fraction (w:vertAlign — Word's built-in
 *  FootnoteReference style is the same ~65% look). */
const VERT_ALIGN_SCALE = 0.65;
/** The baseline shift as a fraction of the BASE size: superscript raises by
 *  ~1/3 em (CSS `super`), subscript sinks by ~1/6 em. */
export const VERT_ALIGN_RISE = 0.34;
export const VERT_ALIGN_DROP = 0.17;

/** The size a style's glyphs measure and paint at — the base size scaled
 *  down for a raised/lowered run. Measuring (analyze/cssFontOf) and painting
 *  (the renderer's fontSize) must both go through this so the two never
 *  drift. */
export function vertAlignedSizePx(style: LayoutTextStyle): number {
  return style.verticalAlign ? style.sizePx * VERT_ALIGN_SCALE : style.sizePx;
}

/** The baseline offset a raised/lowered run paints at, px (negative = up). */
export function vertAlignBaselineShiftPx(style: LayoutTextStyle): number {
  if (style.verticalAlign === "superscript") return -style.sizePx * VERT_ALIGN_RISE;
  if (style.verticalAlign === "subscript") return style.sizePx * VERT_ALIGN_DROP;
  return 0;
}

/** The alphabetic baseline's offset below a painted Text element's top: the
 *  painter pins each Text's lineHeight to the font size (px form), and
 *  Leafer's baseline formula ((lineHeight + 0.7·fontSize) / 2) then puts the
 *  baseline at 0.85 × fontSize. Consumers that must anchor where the glyphs
 *  actually draw (the caret map's ink band) go through this — if the
 *  painter's lineHeight pin ever changes, this is the one place to update. */
export function leaferBaselinePadPx(fontSize: number): number {
  return 0.85 * fontSize;
}

/** A face's alphabetic baseline depth as a fraction of the font size — where
 *  the glyphs actually hang: Word draws its baseline winAscent/upem below
 *  the line top (GDI's ascent), and canvas fillText hangs the glyphs on the
 *  baseline we hand it, so anchoring there is what makes the paint match
 *  Word. The 0.85 constant this replaces was Leafer's element formula whose
 *  near-equality with DengXian's 0.81 masked the drift for Latin faces
 *  (Calibri 0.95, Segoe UI 1.08 — text rode visibly high). Resolution:
 *  Word's tabulated number, else the painting engine's own fontBoundingBox
 *  (untabulated faces), else the 0.85 constant. Cached per face. */
const baselineShareCache = new Map<string, number>();
let baselineCanvas: HTMLCanvasElement | null = null;

export function baselineShareOf(family: string, bold: boolean, italic: boolean): number {
  const key = `${family}|${bold ? "b" : ""}${italic ? "i" : ""}`;
  const cached = baselineShareCache.get(key);
  if (cached != null) return cached;
  const word = WORD_FONT_METRICS[family.trim().toLowerCase()];
  let share = word ? word.winAscent / word.upem : 0;
  if (share === 0 && typeof document !== "undefined") {
    baselineCanvas ??= document.createElement("canvas");
    const ctx = baselineCanvas.getContext("2d");
    if (ctx) {
      ctx.font = `${italic ? "italic " : ""}${bold ? "bold " : ""}100px "${family.replace(/"/g, '\\"')}", serif`;
      const m = ctx.measureText("中Ag");
      if (m.fontBoundingBoxAscent > 0) share = m.fontBoundingBoxAscent / 100;
    }
  }
  if (share === 0) share = 0.85;
  baselineShareCache.set(key, share);
  return share;
}

/** A run's baseline depth in px — the share above times the painted size.
 *  `text` picks the script slot (a run renders its CJK half in a face whose
 *  baseline usually sits deeper than the Latin one). */
export function baselinePadPxOf(style: LayoutTextStyle, text: string): number {
  const family = familyOfSlot(style.family, isCjkText(text));
  return (
    baselineShareOf(family, style.bold === true, style.italic === true) * vertAlignedSizePx(style)
  );
}

/** Analyzes and caches runs. One instance per layout pass; the cache key
 *  covers everything a metric depends on, so re-flows and re-sizes pay the
 *  cheap path (same determinism contract the paginator was built on). */
export class TextMeasurer {
  private readonly cache = new Map<string, AnalyzedText>();

  constructor(private readonly metrics: FontMetrics) {}

  clearCache(): void {
    this.cache.clear();
  }

  /** The natural line height of a style's default face (ratio × size) — the
   *  paragraph strut metric when no text run exists to measure. Resolves the
   *  latin slot for script-slotted families (the ¶-mark glyph's usual face). */
  naturalOf(style: LayoutTextStyle): number {
    const family = familyOfSlot(style.family, false);
    return (
      this.metrics.normalRatio({ family, bold: style.bold, italic: style.italic }) *
      vertAlignedSizePx(style)
    );
  }

  analyze(text: string, style: LayoutTextStyle): AnalyzedText {
    // The key uses the SCALED size: raised/lowered runs of the same base face
    // measure identically, so one cache entry serves both.
    const key = `${text} ${familyKey(style.family)} ${vertAlignedSizePx(style)} ${style.bold ? "b" : ""}${style.italic ? "i" : ""}`;
    const cached = this.cache.get(key);
    if (cached) return cached;

    const analyzed = this.analyzeUncached(text, style);
    // Evict one oldest entry (Map iteration = insertion order) instead of
    // clearing wholesale — a clear wipes the warm working set mid-pass and
    // every subsequent analyze re-pays the full segmentation.
    if (this.cache.size >= CACHE_LIMIT) {
      const oldest = this.cache.keys().next().value;
      if (oldest != null) this.cache.delete(oldest);
    }
    this.cache.set(key, analyzed);
    return analyzed;
  }

  private analyzeUncached(text: string, style: LayoutTextStyle): AnalyzedText {
    const segments: ScriptSegment[] = [];
    let hasCjk = false;
    let naturalPx = 0;
    let segStart = 0;
    let segIsCjk = false;
    const flush = (end: number): void => {
      if (end <= segStart) return;
      const segment = text.slice(segStart, end);
      segments.push({ text: segment, isCjk: segIsCjk });
      const family = familyOfSlot(style.family, segIsCjk);
      const natural =
        this.metrics.normalRatio({ family, bold: style.bold, italic: style.italic }) *
        vertAlignedSizePx(style);
      if (natural > naturalPx) naturalPx = natural;
    };
    let i = 0;
    while (i < text.length) {
      const lead = text.charCodeAt(i);
      const width = lead >= 0xd800 && lead <= 0xdbff && i + 1 < text.length ? 2 : 1;
      const isCjk = isCjkCodeUnit(text, i);
      if (i === segStart) {
        segIsCjk = isCjk;
      } else if (isCjk !== segIsCjk) {
        flush(i);
        segStart = i;
        segIsCjk = isCjk;
      }
      if (isCjk) hasCjk = true;
      i += width;
    }
    flush(text.length);
    if (naturalPx === 0) naturalPx = vertAlignedSizePx(style) * 1.2;
    return { segments, hasCjk, naturalPx };
  }

  /** One string's advance width — the packer's own canvas measurement (each
   *  script segment in its slot's face, the same fonts a broken line sums),
   *  so a caller-side atom's width never drifts from what the breaker charges
   *  an equivalent run. `whiteSpace` must match the mode the breaker prepares
   *  with (pre-wrap keeps spaces as paid advances; normal collapses them). */
  widthOf(text: string, style: LayoutTextStyle, whiteSpace?: PrepareOptions["whiteSpace"]): number {
    const { segments } = this.analyze(text, style);
    let width = 0;
    for (const seg of segments)
      width += measureNaturalWidth(
        prepareWithSegments(seg.text, cssFontOf(style, familyOfSlot(style.family, seg.isCjk)), {
          letterSpacing: style.letterSpacingPx ?? 0,
          ...(style.kerning ? { kerning: true } : {}),
          whiteSpace,
        }),
      );
    return width;
  }
}

/** The family one script segment of a style renders in (slot by script). */
export function familyOfSlot(family: string | FontSlots, isCjk: boolean): string {
  if (typeof family === "string") return family;
  return (isCjk ? (family.eastAsia ?? family.latin) : (family.latin ?? family.eastAsia)) ?? "";
}

/** Faces Word's own PDFs metric against a legacy peer even when the browser
 *  exposes the newer family. Aptos is the key case: Word kerns its advances
 *  to Arial-like widths, while browser canvas uses the un-kerned face and
 *  inflates line length. */
const METRIC_FAMILY_REPLACEMENTS: Readonly<Record<string, string>> = {
  aptos: "Arial",
  "aptos display": "Arial",
  "liberation serif": "Times New Roman",
  "liberation sans": "Arial",
  "liberation mono": "Courier New",
};

/** Metric-compatible fallbacks for faces Word substitutes by design. They
 *  also cover systems where the originating Linux face is absent. */
const METRIC_FAMILY_FALLBACKS: Readonly<Record<string, string>> = {
  "liberation serif": "Times New Roman",
  "liberation sans": "Arial",
  "liberation mono": "Courier New",
  carlito: "Calibri",
  caladea: "Cambria",
};

/** The CSS family list one face resolves through — `"Family", serif`. Both
 *  measurement (pretext's canvas) and painting (the painter's Leafer Text,
 *  which concatenates fontFamily into its canvas font verbatim) must carry
 *  the same quoted fallback: a bare family name resolves a missing face to
 *  the browser's default font while measurement falls back to serif — two
 *  different faces with different glyph advances, so the painted text drifts
 *  from the laid positions (character overlap on font-missing machines,
 *  macOS against Word's font set being the visible case). */
export function cssFamilyOf(family: string): string {
  if (!family) return "serif";
  const replacement = METRIC_FAMILY_REPLACEMENTS[family.trim().toLowerCase()];
  if (replacement) return `"${replacement}", serif`;
  const quoted = `"${family.replace(/"/g, '\\"')}"`;
  const fallback = METRIC_FAMILY_FALLBACKS[family.trim().toLowerCase()];
  return fallback ? `${quoted}, "${fallback}", serif` : `${quoted}, serif`;
}

/** A CSS font shorthand for one script segment — the string pretext measures
 *  with (canvas measureText) and the painter draws with (LeaferJS), so the
 *  two can never drift apart. */
export function cssFontOf(style: LayoutTextStyle, family: string): string {
  const parts: string[] = [];
  if (style.italic) parts.push("italic");
  if (style.bold) parts.push("bold");
  parts.push(`${vertAlignedSizePx(style)}px`);
  parts.push(cssFamilyOf(family));
  return parts.join(" ");
}

/** A stable cache-key form of a family (slots stringify deterministically
 *  enough — same values, same key; different key order only splits cache
 *  entries, never merges distinct fonts). */
function familyKey(family: string | FontSlots): string {
  return typeof family === "string" ? family : `${family.latin ?? ""}|${family.eastAsia ?? ""}`;
}
