import { isCJK, type WhiteSpaceMode } from "./analysis.js";
import {
  measureNaturalWidth,
  prepareWithSegments,
  type PrepareOptions,
  type PreparedTextWithSegments,
  type LayoutCursor,
} from "./layout.js";
import { type LineBreakCursor, stepPreparedLineGeometry } from "./line-break.js";
import { buildLineTextFromRange, getLineTextCache } from "./line-text.js";
import { getEngineProfile } from "./measurement.js";

// Helper for rich-text inline flow. Under `white-space: normal` (default) it
// collapses boundary whitespace into inter-item gaps, CSS-style. Under
// `pre-wrap` every space stays a real glyph with its own advance inside the
// item's text, so word processors can paint one mark per space; the line
// breaker keeps preserved spaces at line start and hangs them past the wrap
// width at line end. It keeps the core layout API low-level while
// taking over the boring shared work that rich inline demos kept
// reimplementing in userland:
// - collapsed boundary whitespace across item boundaries (normal mode)
// - atomic inline boxes like pills
// - per-item extra horizontal chrome such as padding/borders

declare const preparedRichInlineBrand: unique symbol;

export type RichInlineItem = {
  text: string; // Raw author text, including any leading/trailing collapsible spaces
  font: string; // Canvas font shorthand used to prepare and measure this item
  letterSpacing?: number; // Extra horizontal spacing between graphemes, in CSS px
  kerning?: boolean; // Whether the source run has enabled OpenType kerning
  break?: "normal" | "never"; // `never` keeps the item atomic, like a pill or mention chip
  extraWidth?: number; // Caller-owned horizontal chrome, e.g. padding + border width
};

function prepareOptionsFor(
  letterSpacing: number,
  kerning: boolean,
  preserveSpaces: boolean,
): PrepareOptions | undefined {
  if (!preserveSpaces && letterSpacing === 0 && !kerning) return undefined;
  const options: PrepareOptions = {};
  if (preserveSpaces) options.whiteSpace = "pre-wrap";
  if (letterSpacing !== 0) options.letterSpacing = letterSpacing;
  if (kerning) options.kerning = true;
  return options;
}

export type PreparedRichInline = {
  readonly [preparedRichInlineBrand]: true;
};

export type RichInlineCursor = {
  itemIndex: number;
  segmentIndex: number;
  graphemeIndex: number;
};

export type RichInlineFragment = {
  itemIndex: number; // Index into the original RichInlineItem array
  text: string; // Text slice for this fragment
  gapBefore: number; // Collapsed inter-item gap paid before this fragment on this line
  occupiedWidth: number; // Text width plus the item's extraWidth contribution
  start: LayoutCursor; // Start cursor within the item's prepared text
  end: LayoutCursor; // End cursor within the item's prepared text
};

export type RichInlineFragmentRange = {
  itemIndex: number; // Index into the original RichInlineItem array
  gapBefore: number; // Collapsed inter-item gap paid before this fragment on this line
  occupiedWidth: number; // Text width plus the item's extraWidth contribution
  start: LayoutCursor; // Start cursor within the item's prepared text
  end: LayoutCursor; // End cursor within the item's prepared text
};

export type RichInlineLine = {
  fragments: RichInlineFragment[];
  width: number;
  end: RichInlineCursor;
};

export type RichInlineLineRange = {
  fragments: RichInlineFragmentRange[];
  width: number;
  end: RichInlineCursor;
};

export type RichInlineStats = {
  lineCount: number;
  maxLineWidth: number;
};

type InternalPreparedRichInline = PreparedRichInline & {
  items: PreparedRichInlineItem[];
  itemsBySourceItemIndex: Array<PreparedRichInlineItem | undefined>;
};

type PreparedRichInlineItem = {
  break: "normal" | "never";
  breakBefore: boolean;
  breaksAfterFirstWord: boolean;
  endGraphemeIndex: number;
  endSegmentIndex: number;
  extraWidth: number;
  firstWordWidth: number;
  gapBefore: number;
  naturalWidth: number;
  prepared: PreparedTextWithSegments;
  endsWhitespace: boolean;
  sourceItemIndex: number;
};

const COLLAPSIBLE_BOUNDARY_RE = /[ \t\n\f\r]+/;
const LEADING_COLLAPSIBLE_BOUNDARY_RE = /^[ \t\n\f\r]+/;
const TRAILING_COLLAPSIBLE_BOUNDARY_RE = /[ \t\n\f\r]+$/;
const EMPTY_LAYOUT_CURSOR: LayoutCursor = { segmentIndex: 0, graphemeIndex: 0 };
const RICH_INLINE_START_CURSOR: RichInlineCursor = {
  itemIndex: 0,
  segmentIndex: 0,
  graphemeIndex: 0,
};

function getInternalPreparedRichInline(prepared: PreparedRichInline): InternalPreparedRichInline {
  return prepared as InternalPreparedRichInline;
}

function cloneCursor(cursor: LayoutCursor): LayoutCursor {
  return {
    segmentIndex: cursor.segmentIndex,
    graphemeIndex: cursor.graphemeIndex,
  };
}

function isLineStartCursor(cursor: LayoutCursor): boolean {
  return cursor.segmentIndex === 0 && cursor.graphemeIndex === 0;
}

function getCollapsedSpaceWidth(
  font: string,
  letterSpacing: number,
  kerning: boolean,
  cache: Map<string, number>,
): number {
  const cacheKey = `${font}\u0000${letterSpacing}\u0000${kerning ? "kern" : "none"}`;
  const cached = cache.get(cacheKey);
  if (cached !== undefined) return cached;

  const options = prepareOptionsFor(letterSpacing, kerning, false);
  const joinedWidth = measureNaturalWidth(prepareWithSegments("A A", font, options));
  const compactWidth = measureNaturalWidth(prepareWithSegments("AA", font, options));
  const collapsedWidth = Math.max(0, joinedWidth - compactWidth);
  cache.set(cacheKey, collapsedWidth);
  return collapsedWidth;
}

function prepareWholeItemLine(prepared: PreparedTextWithSegments): {
  endGraphemeIndex: number;
  endSegmentIndex: number;
  width: number;
} | null {
  const end: LineBreakCursor = { segmentIndex: 0, graphemeIndex: 0 };
  const width = stepPreparedLineGeometry(prepared, end, Number.POSITIVE_INFINITY);
  if (width === null) return null;
  return {
    endGraphemeIndex: end.graphemeIndex,
    endSegmentIndex: end.segmentIndex,
    width,
  };
}

type RichInlineFragmentCollector = (
  item: PreparedRichInlineItem,
  gapBefore: number,
  occupiedWidth: number,
  start: LayoutCursor,
  end: LayoutCursor,
) => void;

function endsInsideFirstSegment(segmentIndex: number, graphemeIndex: number): boolean {
  return segmentIndex === 0 && graphemeIndex > 0;
}

function measureFirstWord(prepared: PreparedTextWithSegments): {
  breaksAfter: boolean;
  width: number;
} {
  const chunk = prepared.chunks.find(({ startSegmentIndex, endSegmentIndex }) => {
    return startSegmentIndex < endSegmentIndex;
  });
  if (!chunk) return { breaksAfter: false, width: 0 };

  let width = 0;
  for (let index = chunk.startSegmentIndex; index < chunk.endSegmentIndex; index++) {
    const kind = prepared.kinds[index]!;
    if (kind === "soft-hyphen") {
      return { breaksAfter: true, width };
    }

    const preferredBreaks = prepared.breakablePreferredBreaks[index];
    if (preferredBreaks !== null && preferredBreaks !== undefined) {
      const fitAdvances = prepared.breakableFitAdvances[index]!;
      const preferredBreak = preferredBreaks.find((end) => end > 0);
      if (preferredBreak !== undefined) {
        const graphemeWidths = fitAdvances.slice(0, preferredBreak);
        return {
          breaksAfter: true,
          width: width + graphemeWidths.reduce((sum, advance) => sum + advance, 0),
        };
      }
    }

    if (
      kind === "space" ||
      kind === "preserved-space" ||
      kind === "tab" ||
      kind === "zero-width-break" ||
      kind === "hard-break"
    ) {
      return { breaksAfter: true, width };
    }

    width += prepared.widths[index]!;
  }

  return { breaksAfter: false, width };
}

/** Width of the word beginning at `startIndex`. Rich inline items preserve
 *  author runs, but OOXML often splits one word across runs with no whitespace
 *  between them; a break at that item boundary is a false word boundary. */
function wordClusterWidth(flow: InternalPreparedRichInline, startIndex: number): number {
  let width = 0;
  for (let index = startIndex; index < flow.items.length; index++) {
    const item = flow.items[index]!;
    // CJK text is breakable between graphemes even when it is split across
    // author runs. The whole-word guard is for Latin words; applying it to a
    // CJK item makes a run jump to the next line instead of filling the
    // remaining cells on the current line.
    if (index === startIndex && isCJK(item.prepared.segments[0] ?? "")) return 0;
    if (index > startIndex && item.breakBefore) break;

    const itemWidth = item.gapBefore + item.firstWordWidth + item.extraWidth;
    width += itemWidth;
    if (item.breaksAfterFirstWord || item.break === "never") break;
  }
  return width;
}

/** Whether a fragment holds text from two or more segments, so the line has a
 *  break opportunity inside it. */
function spansSegments(start: LayoutCursor, end: LayoutCursor): boolean {
  return (
    end.segmentIndex > start.segmentIndex + 1 ||
    (end.segmentIndex === start.segmentIndex + 1 && end.graphemeIndex > 0)
  );
}

/** Whether a line may break where one item's text meets the next. Segments the
 *  joined boundary text, so "(" + "alpha" + ")," stays one word while a break
 *  after a space, after a hyphen or between CJK characters remains. */
function canBreakBetween(
  before: PreparedTextWithSegments,
  after: PreparedTextWithSegments,
  font: string,
): boolean {
  const tail = before.segments[before.segments.length - 1];
  const head = after.segments[0];
  if (tail === undefined || head === undefined || /\s$/.test(tail) || /^\s/.test(head)) return true;
  let offset = 0;
  for (const segment of prepareWithSegments(tail + head, font).segments) {
    offset += segment.length;
    if (offset >= tail.length) return offset === tail.length;
  }
  return true;
}

export type RichInlineOptions = {
  whiteSpace?: WhiteSpaceMode; // Defaults to `normal` (boundary collapsing)
};

export function prepareRichInline(
  items: RichInlineItem[],
  options?: RichInlineOptions,
): PreparedRichInline {
  const preserveSpaces = options?.whiteSpace === "pre-wrap";
  const preparedItems: PreparedRichInlineItem[] = [];
  const itemsBySourceItemIndex = Array.from<PreparedRichInlineItem | undefined>({
    length: items.length,
  });
  const collapsedSpaceWidthCache = new Map<string, number>();
  let pendingGapWidth = 0;

  for (let index = 0; index < items.length; index++) {
    const item = items[index]!;
    const letterSpacing = item.letterSpacing ?? 0;
    // Preserve mode keeps every space in the text verbatim: no boundary trim
    // (the line breaker keeps preserved spaces at line start and hangs them
    // at line end), so hasLeading/hasTrailing stay false and
    // pendingGapWidth/gapBefore stay 0 — there is no collapsed gap to pay.
    const hasLeadingWhitespace = preserveSpaces
      ? false
      : LEADING_COLLAPSIBLE_BOUNDARY_RE.test(item.text);
    const hasTrailingWhitespace = preserveSpaces
      ? false
      : TRAILING_COLLAPSIBLE_BOUNDARY_RE.test(item.text);
    const trimmedText = preserveSpaces
      ? item.text
      : item.text
          .replace(LEADING_COLLAPSIBLE_BOUNDARY_RE, "")
          .replace(TRAILING_COLLAPSIBLE_BOUNDARY_RE, "");

    if (trimmedText.length === 0) {
      // docen-local: an empty-text atom (extraWidth only, e.g. an inline image)
      // survives whitespace trimming as a zero-text atomic item. break:'never'
      // keeps it unbreakable; the empty prepared carries no glyphs and
      // materializes as ''.
      const extraWidth = item.extraWidth ?? 0;
      if (extraWidth > 0) {
        const atomicItem: PreparedRichInlineItem = {
          break: "never",
          breakBefore: true,
          breaksAfterFirstWord: false,
          endGraphemeIndex: 0,
          endSegmentIndex: 0,
          extraWidth,
          firstWordWidth: 0,
          gapBefore: pendingGapWidth > 0 ? pendingGapWidth : 0,
          naturalWidth: 0,
          prepared: prepareWithSegments(
            "",
            item.font,
            prepareOptionsFor(0, item.kerning ?? false, false),
          ),
          endsWhitespace: false,
          sourceItemIndex: index,
        };
        preparedItems.push(atomicItem);
        itemsBySourceItemIndex[index] = atomicItem;
        pendingGapWidth = 0;
        continue;
      }
      if (COLLAPSIBLE_BOUNDARY_RE.test(item.text) && pendingGapWidth === 0) {
        pendingGapWidth = getCollapsedSpaceWidth(
          item.font,
          letterSpacing,
          item.kerning ?? false,
          collapsedSpaceWidthCache,
        );
      }
      continue;
    }

    const gapBefore =
      pendingGapWidth > 0
        ? pendingGapWidth
        : hasLeadingWhitespace
          ? getCollapsedSpaceWidth(
              item.font,
              letterSpacing,
              item.kerning ?? false,
              collapsedSpaceWidthCache,
            )
          : 0;
    const startsWhitespace = LEADING_COLLAPSIBLE_BOUNDARY_RE.test(item.text);
    const endsWhitespace = TRAILING_COLLAPSIBLE_BOUNDARY_RE.test(item.text);
    const prepared = prepareWithSegments(
      trimmedText,
      item.font,
      prepareOptionsFor(letterSpacing, item.kerning ?? false, preserveSpaces),
    );
    const wholeLine = prepareWholeItemLine(prepared);
    if (wholeLine === null) {
      pendingGapWidth = hasTrailingWhitespace
        ? getCollapsedSpaceWidth(
            item.font,
            letterSpacing,
            item.kerning ?? false,
            collapsedSpaceWidthCache,
          )
        : 0;
      continue;
    }

    const { breaksAfter: breaksAfterFirstWord, width: firstWordWidth } = measureFirstWord(prepared);
    const previous = preparedItems[preparedItems.length - 1];
    const preparedItem = {
      break: item.break ?? "normal",
      breakBefore:
        gapBefore > 0 ||
        startsWhitespace ||
        previous === undefined ||
        previous.endsWhitespace ||
        previous.break === "never" ||
        item.break === "never" ||
        canBreakBetween(previous.prepared, prepared, item.font),
      breaksAfterFirstWord,
      endGraphemeIndex: wholeLine.endGraphemeIndex,
      endSegmentIndex: wholeLine.endSegmentIndex,
      extraWidth: item.extraWidth ?? 0,
      firstWordWidth,
      gapBefore,
      naturalWidth: wholeLine.width,
      prepared,
      endsWhitespace,
      sourceItemIndex: index,
    } satisfies PreparedRichInlineItem;
    preparedItems.push(preparedItem);
    itemsBySourceItemIndex[index] = preparedItem;

    pendingGapWidth = hasTrailingWhitespace
      ? getCollapsedSpaceWidth(
          item.font,
          letterSpacing,
          item.kerning ?? false,
          collapsedSpaceWidthCache,
        )
      : 0;
  }

  return {
    items: preparedItems,
    itemsBySourceItemIndex,
  } as InternalPreparedRichInline;
}

// Lays out one line. If the line would end inside a word made of several items,
// such as "(" + "alpha" + ")", it lays the line out again just short of where
// that word starts. The line then ends at the last break before the word and the
// whole word moves down. A word that starts the line still breaks at the margin.
function stepRichInlineLine(
  flow: InternalPreparedRichInline,
  maxWidth: number,
  cursor: RichInlineCursor,
  collectFragment?: RichInlineFragmentCollector,
): number | null {
  const engineProfile = getEngineProfile();
  const safeWidth = Math.max(
    1,
    (maxWidth + engineProfile.lineFitEpsilon) * engineProfile.fitWidthFactor,
  );
  return stepRichInlineLineAtWidth(flow, safeWidth, cursor, collectFragment);
}

function stepRichInlineLineAtWidth(
  flow: InternalPreparedRichInline,
  maxWidth: number,
  cursor: RichInlineCursor,
  collectFragment?: RichInlineFragmentCollector,
): number | null {
  const start = { ...cursor };
  const fragments: Parameters<RichInlineFragmentCollector>[] = [];
  const split: { wordStartWidth?: number } = {};
  const width = fillRichInlineLine(
    flow,
    maxWidth,
    cursor,
    collectFragment && ((...args) => fragments.push(args)),
    split,
  );
  // Retry only at a narrower width above the 1px floor, so retries always end.
  const retryWidth = (split.wordStartWidth ?? 0) - 0.01;
  if (retryWidth > 1 && retryWidth < maxWidth) {
    const retryCursor = { ...start };
    const retryLineWidth = stepRichInlineLineAtWidth(
      flow,
      retryWidth,
      retryCursor,
      collectFragment,
    );
    if (retryLineWidth !== null) {
      Object.assign(cursor, retryCursor);
      return retryLineWidth;
    }
  }
  if (width !== null && collectFragment) {
    for (const args of fragments) collectFragment(...args);
  }
  return width;
}

function fillRichInlineLine(
  flow: InternalPreparedRichInline,
  maxWidth: number,
  cursor: RichInlineCursor,
  collectFragment: RichInlineFragmentCollector | undefined,
  split: { wordStartWidth?: number },
): number | null {
  if (flow.items.length === 0 || cursor.itemIndex >= flow.items.length) return null;

  // Whether the line already has a place to break before the current item.
  let hasBreak = false;
  const safeWidth = Math.max(1, maxWidth);
  let lineWidth = 0;
  let remainingWidth = safeWidth;
  let itemIndex = cursor.itemIndex;

  lineLoop: while (itemIndex < flow.items.length) {
    const item = flow.items[itemIndex]!;
    if (
      !isLineStartCursor(cursor) &&
      cursor.segmentIndex === item.endSegmentIndex &&
      cursor.graphemeIndex === item.endGraphemeIndex
    ) {
      itemIndex++;
      cursor.segmentIndex = 0;
      cursor.graphemeIndex = 0;
      continue;
    }

    const gapBefore = lineWidth === 0 ? 0 : item.gapBefore;
    const atItemStart = isLineStartCursor(cursor);
    if (lineWidth > 0 && item.breakBefore) hasBreak = true;
    const splitsWord = lineWidth > 0 && !item.breakBefore && hasBreak;

    if (item.break === "never") {
      if (!atItemStart) {
        itemIndex++;
        cursor.segmentIndex = 0;
        cursor.graphemeIndex = 0;
        continue;
      }

      const occupiedWidth = item.naturalWidth + item.extraWidth;
      const totalWidth = gapBefore + occupiedWidth;
      if (lineWidth > 0 && totalWidth > remainingWidth) break lineLoop;

      collectFragment?.(item, gapBefore, occupiedWidth, cloneCursor(EMPTY_LAYOUT_CURSOR), {
        segmentIndex: item.endSegmentIndex,
        graphemeIndex: item.endGraphemeIndex,
      });
      lineWidth += totalWidth;
      remainingWidth = Math.max(0, safeWidth - lineWidth);
      itemIndex++;
      cursor.segmentIndex = 0;
      cursor.graphemeIndex = 0;
      continue;
    }

    const reservedWidth = gapBefore + item.extraWidth;
    if (lineWidth > 0 && reservedWidth >= remainingWidth) {
      if (splitsWord) split.wordStartWidth = lineWidth;
      break lineLoop;
    }

    if (atItemStart) {
      if (lineWidth > 0 && item.breakBefore && wordClusterWidth(flow, itemIndex) > remainingWidth) {
        break lineLoop;
      }
      const totalWidth = reservedWidth + item.naturalWidth;
      if (totalWidth <= remainingWidth) {
        const end: LayoutCursor = {
          segmentIndex: item.endSegmentIndex,
          graphemeIndex: item.endGraphemeIndex,
        };
        collectFragment?.(
          item,
          gapBefore,
          item.naturalWidth + item.extraWidth,
          cloneCursor(EMPTY_LAYOUT_CURSOR),
          end,
        );
        if (spansSegments(EMPTY_LAYOUT_CURSOR, end)) hasBreak = true;
        lineWidth += totalWidth;
        remainingWidth = Math.max(0, safeWidth - lineWidth);
        itemIndex++;
        cursor.segmentIndex = 0;
        cursor.graphemeIndex = 0;
        continue;
      }
    }

    const availableWidth = Math.max(1, remainingWidth - reservedWidth);
    const lineEnd: LineBreakCursor = {
      segmentIndex: cursor.segmentIndex,
      graphemeIndex: cursor.graphemeIndex,
    };
    const lineWidthForItem = stepPreparedLineGeometry(item.prepared, lineEnd, availableWidth);
    if (lineWidthForItem === null) {
      itemIndex++;
      cursor.segmentIndex = 0;
      cursor.graphemeIndex = 0;
      continue;
    }
    if (
      cursor.segmentIndex === lineEnd.segmentIndex &&
      cursor.graphemeIndex === lineEnd.graphemeIndex
    ) {
      itemIndex++;
      cursor.segmentIndex = 0;
      cursor.graphemeIndex = 0;
      continue;
    }

    const itemOccupiedWidth = lineWidthForItem + item.extraWidth;
    const lineWidthContribution = gapBefore + itemOccupiedWidth;

    // Ending the line here, or partway into this item's first segment, would
    // split a word across items. Ask for a retry that ends the line earlier.
    if (
      splitsWord &&
      (lineWidthContribution > remainingWidth ||
        endsInsideFirstSegment(lineEnd.segmentIndex, lineEnd.graphemeIndex))
    ) {
      split.wordStartWidth = lineWidth;
      break lineLoop;
    }

    // The lower-level walker may force one unit to make progress. If that unit
    // only fits on a fresh line, wrap before this rich item instead.
    if (lineWidth > 0 && atItemStart && lineWidthContribution > remainingWidth) break lineLoop;

    // If the only thing we can fit after paying the boundary gap is a partial
    // slice of the item's first segment, prefer wrapping before the item so we
    // keep whole-word-style boundaries when they exist. Under pre-wrap the
    // boundary space lives inside the previous item's text, so gapBefore is 0 —
    // the partial-first-segment end is itself the word-boundary signal. But
    // once the current line can consume a real breakable unit from the item,
    // stay greedy and keep filling the line.
    if (
      lineWidth > 0 &&
      atItemStart &&
      item.breakBefore &&
      endsInsideFirstSegment(lineEnd.segmentIndex, lineEnd.graphemeIndex)
    ) {
      const freshLineEnd: LineBreakCursor = { segmentIndex: 0, graphemeIndex: 0 };
      const freshLineWidth = stepPreparedLineGeometry(
        item.prepared,
        freshLineEnd,
        Math.max(1, safeWidth - item.extraWidth),
      );
      if (
        freshLineWidth !== null &&
        (freshLineEnd.segmentIndex > lineEnd.segmentIndex ||
          (freshLineEnd.segmentIndex === lineEnd.segmentIndex &&
            freshLineEnd.graphemeIndex > lineEnd.graphemeIndex))
      ) {
        break lineLoop;
      }
    }

    collectFragment?.(item, gapBefore, itemOccupiedWidth, cloneCursor(cursor), {
      segmentIndex: lineEnd.segmentIndex,
      graphemeIndex: lineEnd.graphemeIndex,
    });
    if (spansSegments(cursor, lineEnd)) hasBreak = true;
    lineWidth += lineWidthContribution;
    remainingWidth = Math.max(0, safeWidth - lineWidth);

    if (
      lineEnd.segmentIndex === item.endSegmentIndex &&
      lineEnd.graphemeIndex === item.endGraphemeIndex
    ) {
      itemIndex++;
      cursor.segmentIndex = 0;
      cursor.graphemeIndex = 0;
      continue;
    }

    cursor.segmentIndex = lineEnd.segmentIndex;
    cursor.graphemeIndex = lineEnd.graphemeIndex;
    break;
  }

  if (lineWidth === 0) return null;

  cursor.itemIndex = itemIndex;
  return lineWidth;
}

export function layoutNextRichInlineLineRange(
  prepared: PreparedRichInline,
  maxWidth: number,
  start: RichInlineCursor = RICH_INLINE_START_CURSOR,
): RichInlineLineRange | null {
  const flow = getInternalPreparedRichInline(prepared);
  const end: RichInlineCursor = {
    itemIndex: start.itemIndex,
    segmentIndex: start.segmentIndex,
    graphemeIndex: start.graphemeIndex,
  };
  const fragments: RichInlineFragmentRange[] = [];
  const width = stepRichInlineLine(
    flow,
    maxWidth,
    end,
    (item, gapBefore, occupiedWidth, fragmentStart, fragmentEnd) => {
      fragments.push({
        itemIndex: item.sourceItemIndex,
        gapBefore,
        occupiedWidth,
        start: fragmentStart,
        end: fragmentEnd,
      });
    },
  );
  if (width === null) return null;

  return {
    fragments,
    width,
    end,
  };
}

function materializeFragmentText(
  item: PreparedRichInlineItem,
  fragment: RichInlineFragmentRange,
): string {
  return buildLineTextFromRange(
    item.prepared,
    getLineTextCache(item.prepared),
    fragment.start.segmentIndex,
    fragment.start.graphemeIndex,
    fragment.end.segmentIndex,
    fragment.end.graphemeIndex,
  );
}

// Bridge from cheap range walking to full fragment text. Lets callers do
// shrinkwrap/virtualization/probing work first, then only pay for text on the
// lines they actually render.
export function materializeRichInlineLineRange(
  prepared: PreparedRichInline,
  line: RichInlineLineRange,
): RichInlineLine {
  const flow = getInternalPreparedRichInline(prepared);
  const fragments: RichInlineFragment[] = [];

  for (let i = 0; i < line.fragments.length; i++) {
    const fragment = line.fragments[i]!;
    const item = flow.itemsBySourceItemIndex[fragment.itemIndex];
    if (item === undefined) throw new Error("Missing rich-text inline item for fragment");
    fragments.push({
      itemIndex: fragment.itemIndex,
      text: materializeFragmentText(item, fragment),
      gapBefore: fragment.gapBefore,
      occupiedWidth: fragment.occupiedWidth,
      start: fragment.start,
      end: fragment.end,
    });
  }

  return {
    fragments,
    width: line.width,
    end: line.end,
  };
}

export function walkRichInlineLineRanges(
  prepared: PreparedRichInline,
  maxWidth: number,
  onLine: (line: RichInlineLineRange) => void,
): number {
  let lineCount = 0;
  let cursor = RICH_INLINE_START_CURSOR;

  while (true) {
    const line = layoutNextRichInlineLineRange(prepared, maxWidth, cursor);
    if (line === null) return lineCount;
    onLine(line);
    lineCount++;
    cursor = line.end;
  }
}

export function measureRichInlineStats(
  prepared: PreparedRichInline,
  maxWidth: number,
): RichInlineStats {
  const flow = getInternalPreparedRichInline(prepared);
  let lineCount = 0;
  let maxLineWidth = 0;
  const cursor: RichInlineCursor = {
    itemIndex: 0,
    segmentIndex: 0,
    graphemeIndex: 0,
  };

  while (true) {
    const lineWidth = stepRichInlineLine(flow, maxWidth, cursor);
    if (lineWidth === null) {
      return {
        lineCount,
        maxLineWidth,
      };
    }
    lineCount++;
    if (lineWidth > maxLineWidth) maxLineWidth = lineWidth;
  }
}
