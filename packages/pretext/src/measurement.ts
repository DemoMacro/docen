import { isCJK } from "./analysis.js";

export type SegmentMetrics = {
  width: number;
  containsCJK: boolean;
  emojiCount?: number;
  cjkCount?: number;
  breakableFitMode?: BreakableFitMode;
  breakableFitAdvances?: number[] | null;
};

export type EngineProfile = {
  lineFitEpsilon: number;
  fitWidthFactor: number;
  carryCJKAfterClosingQuote: boolean;
  breakKeepAllAfterPunctuation: boolean;
  preferPrefixWidthsForBreakableRuns: boolean;
  preferEarlySoftHyphenBreak: boolean;
};

export type BreakableFitMode = "sum-graphemes" | "segment-prefixes" | "pair-context";

let measureContext: CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D | null = null;
const segmentMetricCaches = new Map<string, Map<string, SegmentMetrics>>();
const segmentMetricKerning = new WeakMap<Map<string, SegmentMetrics>, boolean>();
let cachedEngineProfile: EngineProfile | null = null;

// Safari's prefix-fit policy is useful for ordinary word-sized runs, but letting
// it measure every growing prefix of a giant segment recreates a pathological
// superlinear prepare-time path. Past this size, switch to the cheaper
// pair-context model and keep the public behavior linear.
const MAX_PREFIX_FIT_GRAPHEMES = 96;

const emojiPresentationRe = /\p{Emoji_Presentation}/u;
const maybeEmojiRe =
  /[\p{Emoji_Presentation}\p{Extended_Pictographic}\p{Regional_Indicator}\uFE0F\u20E3]/u;
let sharedGraphemeSegmenter: Intl.Segmenter | null = null;
const emojiCorrectionCache = new Map<string, number>();
// docen-local: canvas measureText rounds fullwidth CJK advances UP to the next
// integer pixel, so at a fractional font-size (e.g. 11pt = 14.67px) every CJK
// glyph over-measures by ceil(fs) - fs (~0.33px/char at 11pt), inflating wrapped
// line counts vs the DOM render and breaking edit==render. Auto-detected per
// font via one hidden-span DOM read, mirroring the emoji correction above.
// Integer font sizes have no rounding (delta 0), so the gate skips them.
const cjkCorrectionCache = new Map<string, number>();

export function getMeasureContext(): CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D {
  if (measureContext !== null) return measureContext;

  if (typeof OffscreenCanvas !== "undefined") {
    measureContext = new OffscreenCanvas(1, 1).getContext("2d")!;
    setWordKerningDefault(measureContext);
    return measureContext;
  }

  if (typeof document !== "undefined") {
    measureContext = document.createElement("canvas").getContext("2d")!;
    setWordKerningDefault(measureContext);
    return measureContext;
  }

  throw new Error("Text measurement requires OffscreenCanvas or a DOM canvas context.");
}

/** Word applies kerning only through an explicit w:kern threshold; the canvas
 *  measurement context must not let the browser's default kerning turn a line
 *  that Word wraps into one that just fits. */
function setWordKerningDefault(
  context: CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D,
): void {
  const kerning = context as CanvasRenderingContext2D & { fontKerning?: string };
  kerning.fontKerning = "none";
}

export function getSegmentMetricCache(font: string, kerning = false): Map<string, SegmentMetrics> {
  const key = `${font}\u0000${kerning ? "kern" : "none"}`;
  let cache = segmentMetricCaches.get(key);
  if (!cache) {
    cache = new Map();
    segmentMetricCaches.set(key, cache);
    segmentMetricKerning.set(cache, kerning);
  }
  return cache;
}

export function getSegmentMetrics(seg: string, cache: Map<string, SegmentMetrics>): SegmentMetrics {
  let metrics = cache.get(seg);
  if (metrics === undefined) {
    const ctx = getMeasureContext();
    (ctx as CanvasRenderingContext2D & { fontKerning?: string }).fontKerning =
      segmentMetricKerning.get(cache) ? "normal" : "none";
    metrics = {
      width: ctx.measureText(seg).width,
      containsCJK: isCJK(seg),
    };
    cache.set(seg, metrics);
  }
  return metrics;
}

export function getSpaceKerning(
  previous: string,
  next: string,
  cache: Map<string, SegmentMetrics>,
): number {
  const probe = "\u2028";
  const probeWidth = getSegmentMetrics(probe, cache).width;
  if (Math.abs(probeWidth - getSegmentMetrics(" ", cache).width) > 0.01) return 0;
  const previousChar = previous.at(-1) ?? "";
  const nextChar = next.at(0) ?? "";
  let adjustment = 0;
  if (/[A-Za-z]/.test(previousChar)) {
    adjustment +=
      getSegmentMetrics(previousChar + probe, cache).width -
      getSegmentMetrics(previousChar, cache).width -
      probeWidth;
  }
  if (/[A-Za-z]/.test(nextChar)) {
    adjustment +=
      getSegmentMetrics(probe + nextChar, cache).width -
      getSegmentMetrics(nextChar, cache).width -
      probeWidth;
  }
  return Math.abs(adjustment) > 0.01 ? adjustment : 0;
}

export function getEngineProfile(): EngineProfile {
  if (cachedEngineProfile !== null) return cachedEngineProfile;

  if (typeof navigator === "undefined") {
    cachedEngineProfile = {
      lineFitEpsilon: 0.005,
      fitWidthFactor: 1,
      carryCJKAfterClosingQuote: false,
      breakKeepAllAfterPunctuation: true,
      preferPrefixWidthsForBreakableRuns: false,
      preferEarlySoftHyphenBreak: false,
    };
    return cachedEngineProfile;
  }

  const ua = navigator.userAgent;
  const vendor = navigator.vendor;
  const isSafari =
    vendor === "Apple Computer, Inc." &&
    ua.includes("Safari/") &&
    !ua.includes("Chrome/") &&
    !ua.includes("Chromium/") &&
    !ua.includes("CriOS/") &&
    !ua.includes("FxiOS/") &&
    !ua.includes("EdgiOS/");
  const isChromium =
    ua.includes("Chrome/") ||
    ua.includes("Chromium/") ||
    ua.includes("CriOS/") ||
    ua.includes("Edg/");

  cachedEngineProfile = {
    lineFitEpsilon: isSafari ? 1 / 64 : 0.005,
    fitWidthFactor: 1,
    carryCJKAfterClosingQuote: isChromium,
    breakKeepAllAfterPunctuation: !isSafari,
    preferPrefixWidthsForBreakableRuns: isSafari,
    preferEarlySoftHyphenBreak: isSafari,
  };
  return cachedEngineProfile;
}

export function parseFontSize(font: string): number {
  const m = font.match(/(\d+(?:\.\d+)?)\s*px/);
  return m ? parseFloat(m[1]!) : 16;
}

function getSharedGraphemeSegmenter(): Intl.Segmenter {
  if (sharedGraphemeSegmenter === null) {
    sharedGraphemeSegmenter = new Intl.Segmenter(undefined, { granularity: "grapheme" });
  }
  return sharedGraphemeSegmenter;
}

function isEmojiGrapheme(g: string): boolean {
  return emojiPresentationRe.test(g) || g.includes("\uFE0F");
}

export function textMayContainEmoji(text: string): boolean {
  return maybeEmojiRe.test(text);
}

function getEmojiCorrection(font: string, fontSize: number): number {
  let correction = emojiCorrectionCache.get(font);
  if (correction !== undefined) return correction;

  const ctx = getMeasureContext();
  ctx.font = font;
  const canvasW = ctx.measureText("\u{1F600}").width;
  correction = 0;
  if (canvasW > fontSize + 0.5 && typeof document !== "undefined" && document.body !== null) {
    const span = document.createElement("span");
    span.style.font = font;
    span.style.display = "inline-block";
    span.style.visibility = "hidden";
    span.style.position = "absolute";
    span.textContent = "\u{1F600}";
    document.body.appendChild(span);
    const domW = span.getBoundingClientRect().width;
    document.body.removeChild(span);
    if (canvasW - domW > 0.5) {
      correction = canvasW - domW;
    }
  }
  emojiCorrectionCache.set(font, correction);
  return correction;
}

// docen-local: per-font CJK canvas->DOM advance correction. Canvas measureText
// snaps a fullwidth CJK advance up to an integer px; the DOM renders it at the
// fractional font-size. At 11pt (14.67px) that is ~0.33px/glyph — enough, over a
// paragraph, to flip wrapped line counts vs the rendered cell/box. We probe one
// CJK glyph ('消') via canvas and a hidden DOM span and cache the delta per font,
// then subtract count * delta in getCorrectedSegmentWidth. Threshold 0.01 — the
// delta is sub-pixel, far below emoji's multi-px inflation, and 0 at integer
// font-sizes (no rounding), which the canvasW > fontSize gate already skips.
function getCjkCorrection(font: string, fontSize: number): number {
  let correction = cjkCorrectionCache.get(font);
  if (correction !== undefined) return correction;

  const ctx = getMeasureContext();
  ctx.font = font;
  const canvasW = ctx.measureText("消").width;
  correction = 0;
  if (canvasW > fontSize + 0.01 && typeof document !== "undefined" && document.body !== null) {
    const span = document.createElement("span");
    span.style.font = font;
    span.style.display = "inline-block";
    span.style.visibility = "hidden";
    span.style.position = "absolute";
    span.textContent = "消";
    document.body.appendChild(span);
    const domW = span.getBoundingClientRect().width;
    document.body.removeChild(span);
    if (canvasW - domW > 0.01) {
      correction = canvasW - domW;
    }
  }
  cjkCorrectionCache.set(font, correction);
  return correction;
}

function countEmojiGraphemes(text: string): number {
  let count = 0;
  const graphemeSegmenter = getSharedGraphemeSegmenter();
  for (const g of graphemeSegmenter.segment(text)) {
    if (isEmojiGrapheme(g.segment)) count++;
  }
  return count;
}

// docen-local: count CJK graphemes for the per-glyph advance correction above.
function countCjkGraphemes(text: string): number {
  let count = 0;
  const graphemeSegmenter = getSharedGraphemeSegmenter();
  for (const g of graphemeSegmenter.segment(text)) {
    if (isCJK(g.segment)) count++;
  }
  return count;
}

function getEmojiCount(seg: string, metrics: SegmentMetrics): number {
  if (metrics.emojiCount === undefined) {
    metrics.emojiCount = countEmojiGraphemes(seg);
  }
  return metrics.emojiCount;
}

// docen-local: lazily cache the CJK grapheme count on the segment metrics; pure
// Latin segments (containsCJK false) short-circuit to 0 with no segmentation.
function getCjkCount(seg: string, metrics: SegmentMetrics): number {
  if (!metrics.containsCJK) return 0;
  if (metrics.cjkCount === undefined) {
    metrics.cjkCount = countCjkGraphemes(seg);
  }
  return metrics.cjkCount;
}

export function getCorrectedSegmentWidth(
  seg: string,
  metrics: SegmentMetrics,
  emojiCorrection: number,
  cjkCorrection = 0,
): number {
  let width = metrics.width;
  if (emojiCorrection !== 0) width -= getEmojiCount(seg, metrics) * emojiCorrection;
  // docen-local: subtract the canvas->DOM rounding delta for every CJK glyph.
  if (cjkCorrection !== 0) width -= getCjkCount(seg, metrics) * cjkCorrection;
  return width;
}

export function getSegmentBreakableFitAdvances(
  seg: string,
  metrics: SegmentMetrics,
  cache: Map<string, SegmentMetrics>,
  emojiCorrection: number,
  cjkCorrection: number,
  mode: BreakableFitMode,
): number[] | null {
  if (metrics.breakableFitAdvances !== undefined && metrics.breakableFitMode === mode) {
    return metrics.breakableFitAdvances;
  }
  metrics.breakableFitMode = mode;

  const graphemeSegmenter = getSharedGraphemeSegmenter();
  const graphemes: string[] = [];
  for (const gs of graphemeSegmenter.segment(seg)) {
    graphemes.push(gs.segment);
  }
  if (graphemes.length <= 1) {
    metrics.breakableFitAdvances = null;
    return metrics.breakableFitAdvances;
  }

  if (mode === "sum-graphemes") {
    const advances: number[] = [];
    for (const grapheme of graphemes) {
      const graphemeMetrics = getSegmentMetrics(grapheme, cache);
      advances.push(
        getCorrectedSegmentWidth(grapheme, graphemeMetrics, emojiCorrection, cjkCorrection),
      );
    }
    metrics.breakableFitAdvances = advances;
    return metrics.breakableFitAdvances;
  }

  if (mode === "pair-context" || graphemes.length > MAX_PREFIX_FIT_GRAPHEMES) {
    const advances: number[] = [];
    let previousGrapheme: string | null = null;
    let previousWidth = 0;

    for (const grapheme of graphemes) {
      const graphemeMetrics = getSegmentMetrics(grapheme, cache);
      const currentWidth = getCorrectedSegmentWidth(
        grapheme,
        graphemeMetrics,
        emojiCorrection,
        cjkCorrection,
      );

      if (previousGrapheme === null) {
        advances.push(currentWidth);
      } else {
        const pair = previousGrapheme + grapheme;
        const pairMetrics = getSegmentMetrics(pair, cache);
        advances.push(
          getCorrectedSegmentWidth(pair, pairMetrics, emojiCorrection, cjkCorrection) -
            previousWidth,
        );
      }

      previousGrapheme = grapheme;
      previousWidth = currentWidth;
    }

    metrics.breakableFitAdvances = advances;
    return metrics.breakableFitAdvances;
  }

  const advances: number[] = [];
  let prefix = "";
  let prefixWidth = 0;

  for (const grapheme of graphemes) {
    prefix += grapheme;
    const prefixMetrics = getSegmentMetrics(prefix, cache);
    const nextPrefixWidth = getCorrectedSegmentWidth(
      prefix,
      prefixMetrics,
      emojiCorrection,
      cjkCorrection,
    );
    advances.push(nextPrefixWidth - prefixWidth);
    prefixWidth = nextPrefixWidth;
  }

  metrics.breakableFitAdvances = advances;
  return metrics.breakableFitAdvances;
}

export function getFontMeasurementState(
  font: string,
  needsEmojiCorrection: boolean,
  needsCjkCorrection: boolean,
  kerning = false,
): {
  cache: Map<string, SegmentMetrics>;
  fontSize: number;
  emojiCorrection: number;
  cjkCorrection: number;
} {
  const ctx = getMeasureContext();
  ctx.font = font;
  (ctx as CanvasRenderingContext2D & { fontKerning?: string }).fontKerning = kerning
    ? "normal"
    : "none";
  const cache = getSegmentMetricCache(font, kerning);
  const fontSize = parseFontSize(font);
  const emojiCorrection = needsEmojiCorrection ? getEmojiCorrection(font, fontSize) : 0;
  // docen-local: only probe the CJK delta when the run actually contains CJK,
  // so Latin-only fonts never pay for the hidden-span DOM read.
  const cjkCorrection = needsCjkCorrection ? getCjkCorrection(font, fontSize) : 0;
  return { cache, fontSize, emojiCorrection, cjkCorrection };
}

export function clearMeasurementCaches(): void {
  segmentMetricCaches.clear();
  emojiCorrectionCache.clear();
  cjkCorrectionCache.clear();
  sharedGraphemeSegmenter = null;
}
