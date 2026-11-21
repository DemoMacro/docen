// Layout results — what the engine produces for a block. Coordinates are
// block-relative (a paragraph's line Y starts at its content top; a cell's
// blocks start inside its insets). The flow (page boxing) and the renderer
// (LeaferJS) consume these; `endInlineIndex` marks the source inline a line's
// content ends at (a coarse split-point for page breaking).

import type {
  LayoutBorderEdge,
  LayoutCellInsets,
  LayoutCombine,
  LayoutDrawing,
  LayoutIndent,
  LayoutInline,
  LayoutLineHeight,
  LayoutMathPart,
  LayoutParagraph,
  LayoutParagraphBorderEdge,
  LayoutRuby,
  LayoutTableBorders,
} from "./layout-doc";

export interface LaidOutTextItem {
  kind: "text";
  /** Index into the paragraph's `inline` array. */
  inlineIndex: number;
  /** The run's whitespace-collapsed slice for this line — the string the
   *  renderer paints (leading spaces of soft wraps collapsed, runs joined),
   *  not a verbatim slice of the source run's text. */
  text: string;
  xPx: number;
  widthPx: number;
  /** Carried from the source inline item (a numbering marker): synthesized
   *  paint content with no document-model character behind it. */
  synthetic?: boolean;
  /** The phonetic guide riding this item — present only when the run's full
   *  text landed on this line (a ruby split across lines annotates neither
   *  half; the 拼音指南 dialog annotates per character, where this never
   *  fires). */
  ruby?: LayoutRuby;
  /** The base text's drop below the line top — the annotation space the
   *  painter sinks the glyphs by and the caret band anchors to. */
  rubyLiftPx?: number;
  /** Two-lines-in-one (双行合一): the item's text packs into these two
   *  half-size lines (plus optional brackets) inside a normal line box. */
  combine?: LayoutCombine;
}

export interface LaidOutPictureItem {
  kind: "picture";
  inlineIndex: number;
  xPx: number;
  widthPx: number;
  heightPx: number;
  /** A paragraph bullet picture: baseline-aligned, but excluded from the
   *  line's natural height. */
  marker?: boolean;
}

export interface LaidOutTabItem {
  kind: "tab";
  inlineIndex: number;
  /** The tab's advance interval: from the preceding content's end to the
   *  following content's start (a right stop lands the next run's right edge
   *  at the stop). The painter draws the leader fill across it. */
  xPx: number;
  widthPx: number;
  leader?: "dot" | "heavy" | "hyphen" | "middleDot" | "underscore";
}

export interface LaidOutMathItem {
  kind: "math";
  inlineIndex: number;
  xPx: number;
  widthPx: number;
  heightPx: number;
  label: string;
  parts?: LayoutMathPart[];
}

export interface LaidOutHorizontalRuleItem {
  kind: "horizontalRule";
  inlineIndex: number;
  xPx: number;
  widthPx: number;
  heightPx: number;
  color?: string;
}

export type LaidOutLineItem =
  | LaidOutTextItem
  | LaidOutPictureItem
  | LaidOutTabItem
  | LaidOutMathItem
  | LaidOutHorizontalRuleItem;

export interface LaidOutLine {
  yPx: number;
  heightPx: number;
  /** The line's max text natural height (0 when no text) — the half-leading
   *  reference when a grid span centers its content. */
  naturalPx: number;
  /** The line's largest run font size (undefined on textless lines) — the
   *  EM-box reference Word centers in a grid span (corpus-verified: the honor
   *  table's rows center the 12pt em box, ~10px above in a 34.7px cell line;
   *  the browser font box the natural height measures runs ~0.3em deeper). */
  textEmPx?: number;
  /** The line's alphabetic baseline depth below the line top's leading pad
   *  (px): the dominant face's ascent at its painted size, max over the
   *  line's runs — every run hangs on this one baseline. Undefined on
   *  textless lines (and test fixtures); consumers fall back to 0.85 × the
   *  font size (Leafer's element formula). */
  baselinePadPx?: number;
  /** The height is docGrid-derived in the body flow: Word centers the natural
   *  box in the span; a non-grid multiple-spacing line scales the whole box
   *  (the slack splits on the natural box's ascent:descent ratio). */
  grid?: boolean;
  /** The spacing rule that set this line's height (undefined = no explicit
   *  spacing) — the non-grid leading pad picks the distribution Word uses:
   *  proportional for multiple, extra-space-at-top for atLeast/exact. */
  spacingRule?: LayoutLineHeight["rule"];
  /** A picture floored this line's height — a grid line ceils to whole rows
   *  and centers the picture box itself (its height is the natural box). */
  pictureFloored?: boolean;
  /** The uniform advance squeeze this line's pure-CJK run was compressed by
   *  (Word's compressPunctuation, < 1; undefined = natural advances) — the
   *  item x/width are already scaled; the painter compresses glyph advances
   *  to the item's scaled width and the caret map distributes boundaries by
   *  the same factor. */
  advanceScale?: number;
  /** This line's own first-line indent (w:ind/@w:firstLine, negative for a
   *  hanging indent) — set on the paragraph's FIRST line only, so a split
   * tail's leading line (mid-paragraph, mid-page) carries none. The painter
   * offsets by it instead of guessing from the line index. */
  firstLineIndentPx?: number;
  /** The source inline the line's content ends at — a coarse split-point
   *  marker for page breaking. */
  endInlineIndex: number;
  /** The paragraph's last content line (every group consumed, no hard-break
   *  end) — the only line that carries the paragraph-end mark. Undefined on
   *  wrapped middles and soft-break lines. */
  final?: boolean;
  items: LaidOutLineItem[];
  /** The line's content width (the justification stretch target) — items are
   *  re-spaced so the last one ends here. Undefined on unjustified lines. */
  maxWidthPx?: number;
  /** Per-gap stretch the layout applied (undefined on unjustified lines).
   *  A justified line is any line where this is set — the painter stretches
   *  each item to the next item's x (the last one to `maxWidthPx`). */
  justifyGapPx?: number;
  /** The advance of the closing punctuation hanging past this line's right
   *  edge (w:overflowPunct) — the painter's stretch target for the last item
   *  extends by it, so the full glyphs fill the width and the closer hangs
   *  into the margin at its natural advance. */
  hangPx?: number;
  /** How far the line's content start sits right of the paragraph's text box
   *  edge — set when a wrapSide right/largest float takes the left side and
   *  the text packs past its right edge (the painter shifts the line). */
  xOffsetPx?: number;
}

export interface LaidOutParagraph {
  kind: "paragraph";
  heightPx: number;
  /** Input style identity, mirrored for contextual-spacing collapse. */
  styleId?: string;
  /** The current list level's formatted number, without trailing punctuation. */
  paragraphNumber?: string;
  /** The full formatted list number including ancestor levels. */
  paragraphNumberFull?: string;
  /** The full list number with literal level text removed for STYLEREF \\t. */
  paragraphNumberFullWithoutText?: string;
  /** Input contextual-spacing flag, mirrored for stacking callers. */
  contextualSpacing?: boolean;
  /** Spacing margins for the stacking caller: `beforePx` above, `afterPx`
   *  below (collapse between siblings is the stacker's job). */
  beforePx: number;
  afterPx: number;
  lines: LaidOutLine[];
  /** The input inline atoms, mirrored so the renderer can read the text and
   *  style behind each line item (`inline[item.inlineIndex]`). */
  inline: readonly LayoutInline[];
  /** Horizontal alignment mirrored from the input block. */
  align?: LayoutParagraph["align"];
  /** w:bidi mirrored from the input block: logical start is the right edge. */
  bidirectional?: boolean;
  /** Pagination controls mirrored from the input — the flow strategy's
   *  split/move decisions read them off the laid tree. */
  keepLines?: boolean;
  keepNext?: boolean;
  widowControl?: boolean;
  /** Borders mirrored from the input (w:pBdr) — the painter draws them. */
  borders?: Partial<Record<"top" | "right" | "bottom" | "left", LayoutParagraphBorderEdge>>;
  /** Paragraph shading (w:shd @w:fill), hex RRGGBB, mirrored for the painter. */
  shadingFill?: string;
  /** Indents mirrored from the input — the painter offsets each line's origin
   *  (left on every line, firstLine additionally on line 0; hanging < 0). */
  indent?: LayoutIndent;
  /** ¶-mark strut size in px (w:pPr/w:rPr/w:sz) — the formatting marks' size
   *  fallback on a textless line. */
  markSizePx?: number;
  /** The paragraph's text kept every space as a real glyph (no whitespace
   *  collapse) — the painter paints one mark dot per space and the caret map
   *  treats each as its own cell; absent on collapse-mode paragraphs. */
  preserveSpaces?: boolean;
  /** w:suppressLineNumbers — the paragraph's lines render but do not count
   *  toward the section's line numbering. */
  suppressLineNumbers?: boolean;
  /** Floating drawings anchored to this paragraph, mirrored for the painter
   *  (the flow gives them no height). */
  drawings?: LayoutDrawing[];
  /** The paragraph closes its section — the painter's mark row reads it and
   *  names the break type (mirrors the input block's field). */
  sectionEnd?: boolean | "continuous" | "evenPage" | "oddPage";
}

/** One stacked block with its content-box offset inside the stack (collapsed
 *  before-margins included) — what a renderer needs to place children. */
export interface LaidOutStackItem {
  yPx: number;
  block: LaidOutBlock;
}

export interface LaidOutCell {
  colspan: number;
  /** Grid rows the cell spans (w:vMerge gridSpan resolved by the adapter). */
  rowspan: number;
  /** Effective insets used (cell's own ?? table default, per side). */
  insets: LayoutCellInsets;
  /** Declared border edges, mirrored from the input for the renderer (the
   *  engine only measures them; adjacent-cell collapse is a render concern). */
  borders?: {
    top?: LayoutBorderEdge;
    right?: LayoutBorderEdge;
    bottom?: LayoutBorderEdge;
    left?: LayoutBorderEdge;
  };
  /** Cell shading (hex RRGGBB), mirrored for the renderer. */
  fill?: string;
  /** Sum of the spanned columns' widths minus insets/borders — the width the
   *  cell's blocks wrapped at. */
  innerWidthPx: number;
  /** w:vAlign offset inside the row (the slack above the content when the row
   *  is taller — center/bottom placement). */
  contentOffsetYPx?: number;
  stack: LaidOutStackItem[];
}

export interface LaidOutRow {
  heightPx: number;
  cells: LaidOutCell[];
  /** Leading w:tblHeader row (a contiguous prefix from the first row) — the
   *  flow re-inserts stripped copies when the table splits across pages. */
  tableHeader?: boolean;
  /** w:cantSplit — the row moves whole to the next page instead of splitting
   *  mid-content (unless it is taller than a whole page, where Word force-
   *  splits rather than clip). */
  cantSplit?: boolean;
  /** w:trHeight exact — the row's height is fixed, so mid-content splitting
   *  is meaningless (overflow clips); the flow always moves it whole. */
  exactHeight?: boolean;
}

export interface LaidOutTable {
  kind: "table";
  widthPx: number;
  columnWidthsPx: number[];
  /** w:jc offset from the flow column's left edge (negative when a wider
   *  table centers into the margins). */
  offsetXPx?: number;
  heightPx: number;
  /** Table-level border defaults, mirrored for the renderer (a cell's missing
   *  edge falls back to these per side). */
  borders?: LayoutTableBorders;
  rows: LaidOutRow[];
}

export interface LaidOutGroup {
  kind: "group";
  heightPx: number;
  children: LaidOutStackItem[];
}

/** Mirrors LayoutPlaceholder — geometry only, the renderer draws the label. */
export interface LaidOutPlaceholder {
  kind: "placeholder";
  heightPx: number;
  label?: string;
}

export interface LaidOutPageBreak {
  kind: "pageBreak";
  /** The break's own row height (a grid pitch, or a strut line without one). */
  heightPx: number;
  /** Distinguishes a committed column-break marker from a page-break row. */
  label?: "columnBreak";
}

export type LaidOutBlock =
  | LaidOutParagraph
  | LaidOutTable
  | LaidOutGroup
  | LaidOutPlaceholder
  | LaidOutPageBreak;

/** One laid footnote note at the bottom of a page. */
export interface LaidOutFootnoteNote {
  id: number;
  ordinal: number;
  stack: LaidOutStackItem[];
  heightPx: number;
}

/** The footnote area at the bottom of a page: the separator line and notes. */
export interface LaidOutFootnoteArea {
  /** Page-local content-box Y coordinate where the separator starts. */
  yPx: number;
  /** Width of the footnote separator line in px (Word default: 192 px / 2 in). */
  separatorWidthPx: number;
  notes: LaidOutFootnoteNote[];
  items: LaidOutStackItem[];
  totalHeightPx: number;
}
