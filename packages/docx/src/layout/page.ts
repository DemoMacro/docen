// Section-level projection: the body-child dispatch (placeholders for
// unprojectable shapes), the page-break paragraph split, the flow geometry,
// and the page furniture/background/borders a section paints with.

import {
  twipToPx,
  type LayoutBlock,
  type ProjectedColumns,
  type ProjectedFlowBox,
  type ProjectedLineNumbers,
  type ProjectedPageBackground,
  type ProjectedPageBorder,
  type ProjectedPageBorders,
  type ProjectedPageFurniture,
  type ProjectedPageNumbering,
} from "@docen/layout";
import type { DocumentOptions, SectionChild, SectionOptions } from "@office-open/docx";

type BackgroundRawMedia = { fileName?: string; type?: string; data?: Uint8Array };

function isOn(value: unknown): boolean {
  return value === true || value === "true" || value === "1" || value === "on" || value === "t";
}

/** Read docen's raw package-member fallback fields without widening the public
 *  background type; the structured image/theme fields stay statically typed. */
function rawBackgroundFields(value: DocumentOptions["background"]): {
  rawXml: string;
  rawMedia: BackgroundRawMedia[];
} {
  if (!isRecord(value)) return { rawXml: "", rawMedia: [] };
  return {
    rawXml: typeof value.rawXml === "string" ? value.rawXml : "",
    rawMedia: Array.isArray(value.rawMedia)
      ? value.rawMedia.filter((item): item is BackgroundRawMedia => isRecord(item))
      : [],
  };
}

import {
  resolvePageSize,
  resolveThemedColor,
  themeColorsOf,
  themeFontsOf,
} from "../extensions/utils";
import { indexCharacterStyles } from "../style-cascade";
import type { ProjectContext } from "./context";
import {
  PLACEHOLDER_PX,
  childRunsOf,
  eighthPtToPx,
  isRecord,
  measureTwip,
  num,
  str,
  type BodyParagraph,
  type Rec,
} from "./guards";
import { pictureSrc } from "./media";
import { indexNumberings } from "./numbering";
import { projectParagraph } from "./paragraph";
import { projectTable } from "./table";

// ── section-child dispatch ──

/** One body child → layout block. Unsupported shapes become placeholder
 *  boxes; text and HTML alternative chunks become normal flow paragraphs; zero-height
 *  markers (bookmarks) vanish — both OOXML-faithful. */
export function projectChild(
  child: SectionChild,
  ctx: ProjectContext,
): LayoutBlock | LayoutBlock[] | null {
  if ("paragraph" in child) return projectParagraphBlocks(child.paragraph, ctx);
  if ("table" in child) return projectTable(child.table, ctx);
  if ("toc" in child) return projectToc(child.toc, ctx);
  if ("sdt" in child) return projectSdt(child.sdt, ctx);
  if ("textbox" in child) return projectTextbox(child.textbox, ctx);
  if ("altChunk" in child) return projectAltChunk(child.altChunk, ctx);
  if ("customXml" in child) return projectChildStream(child.customXml, "customXml", ctx);
  if ("bookmarkStart" in child || "bookmarkEnd" in child) return null;
  // Unsupported altChunk formats and rawXml → a labeled box.
  const label = Object.keys(child)[0];
  return { kind: "placeholder", heightPx: PLACEHOLDER_PX, label };
}

function projectAltChunk(
  chunk: Extract<SectionChild, { altChunk: unknown }>["altChunk"],
  ctx: ProjectContext,
): LayoutBlock[] | LayoutBlock {
  if (chunk.contentType !== "text/plain" && chunk.contentType !== "text/html")
    return { kind: "placeholder", heightPx: PLACEHOLDER_PX, label: "altChunk" };
  const text =
    typeof chunk.data === "string" ? chunk.data : new TextDecoder("utf-8").decode(chunk.data);
  const content = chunk.contentType === "text/html" ? textFromHtmlAltChunk(text) : text;
  return content
    .replace(/\r\n?/g, "\n")
    .split("\n")
    .map((line) => projectParagraph(line, ctx));
}

function textFromHtmlAltChunk(html: string): string {
  const withoutNonVisual = html.replace(/<\s*(script|style)\b[^>]*>[\s\S]*?<\/\s*\1\s*>/gi, "");
  const withBreaks = withoutNonVisual
    .replace(/<!--[\s\S]*?-->/g, "")
    .replace(/<\s*br\b[^>]*\/?\s*>/gi, "\n")
    .replace(/<\s*\/\s*(p|div|h[1-6]|tr|table|section|article|blockquote|li)\b[^>]*>/gi, "\n")
    .replace(/<\s*(p|div|h[1-6]|tr|table|section|article|blockquote)\b[^>]*>/gi, "")
    .replace(/<\s*li\b[^>]*>/gi, "• ")
    .replace(/<[^>]*>/g, "");
  return decodeHtmlEntities(withBreaks)
    .replace(/[ \t]*\n[ \t]*/g, "\n")
    .trim();
}

function decodeHtmlEntities(value: string): string {
  const entities: Record<string, string> = {
    amp: "&",
    apos: "'",
    gt: ">",
    lt: "<",
    nbsp: " ",
    quot: '"',
  };
  return value.replace(/&(#x[\da-f]+|#\d+|[a-z]+);/gi, (match, token: string) => {
    if (token.startsWith("#x") || token.startsWith("#X")) {
      const codePoint = Number.parseInt(token.slice(2), 16);
      return validCodePoint(codePoint) ? String.fromCodePoint(codePoint) : match;
    }
    if (token.startsWith("#")) {
      const codePoint = Number.parseInt(token.slice(1), 10);
      return validCodePoint(codePoint) ? String.fromCodePoint(codePoint) : match;
    }
    return entities[token.toLowerCase()] ?? match;
  });
}

function validCodePoint(value: number): boolean {
  return Number.isInteger(value) && value >= 0 && value <= 0x10ffff;
}

/** Children of a transparent container → plain blocks (recursed through the
 *  child dispatch), or a labeled placeholder when nothing projects — the
 *  container still reserves its line. */
function projectChildStream(
  container: unknown,
  label: string,
  ctx: ProjectContext,
): LayoutBlock | LayoutBlock[] | null {
  const children =
    isRecord(container) && Array.isArray(container.children) ? container.children : [];
  const blocks = projectChildren(children, ctx);
  return blocks.length > 0 ? blocks : { kind: "placeholder", heightPx: PLACEHOLDER_PX, label };
}

function projectChildren(children: readonly unknown[], ctx: ProjectContext): LayoutBlock[] {
  const blocks: LayoutBlock[] = [];
  for (const entry of children) {
    if (!isRecord(entry)) continue;
    const projected = projectChild(entry as SectionChild, ctx);
    if (!projected) continue;
    if (Array.isArray(projected)) blocks.push(...projected);
    else blocks.push(projected);
  }
  return blocks;
}

/** A content control is transparent in the flow: its children project as
 *  plain blocks (Word's default view shows the content bare, no chrome). */
function projectSdt(sdt: unknown, ctx: ProjectContext): LayoutBlock | LayoutBlock[] | null {
  return projectChildStream(sdt, "sdt", ctx);
}

/** A legacy VML text box is transparent in the flow too: its w:txbxContent
 *  children project as plain blocks. Floating the box at its VML position is
 *  a rendering concern for later — the text itself must not vanish. */
function projectTextbox(box: unknown, ctx: ProjectContext): LayoutBlock | LayoutBlock[] | null {
  return projectChildStream(box, "textbox", ctx);
}

/** A rendered TOC is plain paragraphs (TOC1-9 styles, tab + page number) —
 *  Word lays entries out exactly so. Each entry's paragraph carries its own
 *  style/tab stops, and the HYPERLINK fields project as their cached result
 *  text, so the entries flow as real blocks with real line heights. An
 *  unexpanded field (no entries) stays a placeholder — Word shows a field
 *  result there, not blank space. */
function projectToc(toc: unknown, ctx: ProjectContext): LayoutBlock | LayoutBlock[] | null {
  if (!isRecord(toc)) {
    return { kind: "placeholder", heightPx: PLACEHOLDER_PX, label: "toc" };
  }
  const children = [
    ...(Array.isArray(toc.leading) ? toc.leading : []),
    ...(Array.isArray(toc.entries) ? toc.entries : []),
    ...(Array.isArray(toc.trailing) ? toc.trailing : []),
  ];
  const blocks = projectChildren(children, ctx);
  return blocks.length > 0
    ? blocks
    : { kind: "placeholder", heightPx: PLACEHOLDER_PX, label: "toc" };
}

/** A run-level page break (w:br type=page) or column break (w:br
 *  type=column) splits its paragraph: the flow engine consumes pageBreak /
 *  columnBreak blocks, so the paragraph is re-emitted around each break with
 *  its properties intact (Word keeps the paragraph running onto the next
 *  page/column). An empty chunk flushes to nothing: the paragraph mark rides
 *  on the break's own line (Word shows "———page break———¶" as one row), so a
 *  trailing break must not leave an empty paragraph behind on the next page. */
export function projectParagraphBlocks(
  p: BodyParagraph,
  ctx: ProjectContext,
): LayoutBlock | LayoutBlock[] {
  const runs: readonly unknown[] = childRunsOf(p);
  if (!runs.some((run) => isRecord(run) && (run.pageBreak === true || run.columnBreak === true))) {
    return projectParagraph(p, ctx);
  }
  const out: LayoutBlock[] = [];
  let chunk: unknown[] = [];
  let firstLineConsumed = false;
  const flush = (resetFirstLine = false): void => {
    if (chunk.length === 0) return;
    const paragraph = { ...(isRecord(p) ? p : {}), children: chunk } as BodyParagraph & {
      indent?: { firstLine?: number };
    };
    if (resetFirstLine && isRecord(paragraph.indent)) {
      paragraph.indent = { ...paragraph.indent, firstLine: 0 };
    }
    out.push(projectParagraph(paragraph, ctx));
    chunk = [];
  };
  for (const run of runs) {
    if (isRecord(run) && run.pageBreak === true) {
      const hadContent = chunk.length > 0;
      flush();
      if (hadContent) firstLineConsumed = true;
      out.push({ kind: "pageBreak" });
    } else if (isRecord(run) && run.columnBreak === true) {
      const hadContent = chunk.length > 0;
      flush();
      if (hadContent) firstLineConsumed = true;
      out.push({ kind: "columnBreak" });
    } else {
      chunk.push(run);
    }
  }
  flush(firstLineConsumed);
  return out;
}

// ── section flow geometry ──

export function projectFlowBox(
  properties: unknown,
  settings?: { gutterAtTop?: boolean | string; mirrorMargins?: boolean | string },
): ProjectedFlowBox {
  const sp: Rec = isRecord(properties) ? properties : {};
  const { width, height } = resolvePageSize(sp.pageSize);
  const m: Rec = isRecord(sp.pageMargin) ? sp.pageMargin : {};
  const side = (v: unknown, d: number): number => twipToPx(measureTwip(v) ?? d);
  const top = side(m.top, 1440);
  const bottom = side(m.bottom, 1440);
  const left = side(m.left, 1800);
  const right = side(m.right, 1800);
  const gutter = side(m.gutter, 0);
  const gutterValue = settings?.gutterAtTop;
  const gutterAtTop = isOn(gutterValue);
  const grid: Rec = isRecord(sp.grid) ? sp.grid : {};
  const pitchTw = measureTwip(grid.linePitch);
  const linePitchPx =
    grid.type && grid.type !== "default" && pitchTw && pitchTw > 0 ? twipToPx(pitchTw) : undefined;
  return {
    pageWidthPx: twipToPx(width),
    pageHeightPx: twipToPx(height),
    contentWidthPx: twipToPx(width) - left - right - (gutterAtTop ? 0 : gutter),
    contentHeightPx: twipToPx(height) - top - bottom - (gutterAtTop ? gutter : 0),
    contentLeftPx: left + (gutterAtTop || isOn(sp.rtlGutter) ? 0 : gutter),
    contentTopPx: top + (gutterAtTop ? gutter : 0),
    mirrorMargins: isOn(settings?.mirrorMargins) ? true : undefined,
    linePitchPx,
    verticalAlign:
      sp.verticalAlign === "center" || sp.verticalAlign === "both" || sp.verticalAlign === "bottom"
        ? sp.verticalAlign
        : undefined,
  };
}

/** A section's header/footer slot group as carried on SectionOptions — the
 *  headers and footers shapes are identical, so one type serves both. */
type FurnitureSlotGroup = NonNullable<SectionOptions["headers"]>;

/** Word: a section lacking a header/footer reference is linked to the
 *  previous section's — resolve the effective slots forward per slot, so a
 *  section that defines only `first` still inherits `default`/`even`. The
 *  result feeds projection only; the document JSON keeps the reference-less
 *  shape (absence is the XML's own inheritance semantics on export). */
export function inheritFurnitureSlots(
  own: FurnitureSlotGroup | undefined,
  prev: FurnitureSlotGroup | undefined,
): FurnitureSlotGroup | undefined {
  if (own == null) return prev;
  if (prev == null) return own;
  return {
    default: own.default ?? prev.default,
    first: own.first ?? prev.first,
    even: own.even ?? prev.even,
    odd: own.odd ?? prev.odd,
  };
}

/** Project a section's headers/footers. An absent slot stays undefined (the
 *  painter falls back per OOXML: page 1 without titlePage and even pages
 *  without evenAndOddHeaders both use `default`). */
export function projectPageFurniture(
  section: SectionOptions | undefined,
  doc: DocumentOptions,
): ProjectedPageFurniture {
  const ctx: ProjectContext = {
    styles: doc.styles,
    characterStyles: indexCharacterStyles(doc.styles),
    numberings: indexNumberings(doc.numbering),
    themeFonts: themeFontsOf(
      doc.theme?.fontScheme,
      doc.settings?.themeFontLang?.eastAsia ?? "zh-CN",
    ),
    themeColors: themeColorsOf(doc.theme?.colorScheme),
    formatScheme: doc.theme?.formatScheme,
    listCounters: new Map(),
    openComments: new Set(),
    defaultTabStopPx:
      measureTwip(doc.settings?.defaultTabStop) != null &&
      measureTwip(doc.settings?.defaultTabStop)! > 0
        ? twipToPx(measureTwip(doc.settings?.defaultTabStop)!)
        : undefined,
    // Word forbids footnote references in headers/footers — a fresh counter
    // keeps the furniture walk independent even if malformed input carries one.
    footnoteOrdinals: new Map(),
    endnoteOrdinals: new Map(),
  };
  const projectSlots = (side: unknown): LayoutBlock[] | undefined => {
    if (!Array.isArray(side)) return undefined;
    const blocks: LayoutBlock[] = [];
    for (const child of side) {
      const block = projectChild(child, ctx);
      if (Array.isArray(block)) blocks.push(...block);
      else if (block) blocks.push(block);
    }
    return blocks.length > 0 ? blocks : undefined;
  };
  const props: Rec = isRecord(section?.properties) ? section.properties : {};
  const margin: Rec = isRecord(props.pageMargin) ? props.pageMargin : {};
  return {
    header: projectSlots(section?.headers?.default),
    firstHeader: projectSlots(section?.headers?.first),
    evenHeader: projectSlots(section?.headers?.even),
    oddHeader: projectSlots(section?.headers?.odd),
    footer: projectSlots(section?.footers?.default),
    firstFooter: projectSlots(section?.footers?.first),
    evenFooter: projectSlots(section?.footers?.even),
    oddFooter: projectSlots(section?.footers?.odd),
    titlePage: props.titlePage === true,
    evenAndOddHeaders: isOn(doc.settings?.evenAndOddHeaders),
    headerDistancePx: twipToPx(measureTwip(margin.header) ?? 720),
    footerDistancePx: twipToPx(measureTwip(margin.footer) ?? 720),
  };
}

/** Project w:background. A v:fill pattern's 1bpp hatch tile paints threads
 *  (set bits) in the fill's color2 and gaps (clear bits) in w:color — but
 *  Word's own rasterization smooths the weave into a near-flat tint (the PDF
 *  reference shows the same bit coverage with far weaker periodicity), and a
 *  1:1 dot screen on the canvas reads as harsh yellow speckle against it.
 *  Average the two colors by bit coverage into one flat color instead. */
export function projectPageBackground(
  doc: DocumentOptions,
  themeColors?: ProjectContext["themeColors"],
): ProjectedPageBackground | undefined {
  const bg = doc.background;
  if (!bg) return undefined;
  const { rawXml, rawMedia } = rawBackgroundFields(bg);
  const raw = rawXml;
  const hexOf = (m: RegExpMatchArray | null): string | undefined =>
    m ? m[1].toUpperCase() : undefined;
  // The structured color is the primary source (a plain w:background @w:color
  // parses there and never round-trips a rawXml); the verbatim XML arm is the
  // pattern-fill fallback.
  const structured = resolveThemedColor(bg, themeColors);
  const color = structured ?? hexOf(raw.match(/<w:background[^>]*\sw:color="([0-9A-Fa-f]{6})"/));
  const out: ProjectedPageBackground = color ? { color } : {};
  // Word's Fill Effects → Picture: a full-page image fill (v:fill
  // type="frame"). The structured `image` arm carries {type,data} directly;
  // the round-trip rawXml arm references media through the v:fill's rId
  // placeholder.
  const frameFill = raw.match(/<v:fill[^>]*type="frame"[^>]*>/);
  const frameRid = frameFill?.[0].match(/\sr:id="\{?([^"}]+)\}?"/)?.[1];
  const frameMedia =
    frameRid !== undefined ? rawMedia.find((m) => m.fileName === frameRid) : undefined;
  const frameData = bg.image?.data ?? frameMedia?.data;
  if (frameData != null) {
    const src = pictureSrc({ type: bg.image?.type ?? frameMedia?.type, data: frameData });
    if (src) return { color, image: src };
  }
  const fill = raw.match(/<v:fill[^>]*type="pattern"[^>]*>/);
  const rid = fill?.[0].match(/\sr:id="\{?([^"}]+)\}?"/)?.[1];
  const media =
    (rid ? rawMedia.find((m) => m.fileName === rid) : undefined) ??
    rawMedia.find((m) => m.type === "bmp");
  const data = media?.data;
  if (!fill || !data) return Object.keys(out).length > 0 ? out : undefined;
  if (
    data.length < 62 ||
    data[0] !== 0x42 ||
    data[1] !== 0x4d // "BM" — a complete BMP file
  ) {
    return out;
  }
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  const headerSize = view.getUint32(14, true);
  const width = view.getInt32(18, true);
  const height = Math.abs(view.getInt32(22, true));
  const bpp = view.getUint16(28, true);
  const clrUsed = view.getUint32(46, true) || (bpp <= 8 ? 1 << bpp : 0);
  const dataAt = view.getUint32(10, true);
  if (
    bpp !== 1 ||
    clrUsed !== 2 ||
    width <= 0 ||
    height <= 0 ||
    width > 64 ||
    height > 64 ||
    dataAt < 14 + headerSize + 8 ||
    dataAt + Math.ceil(width / 8) * height > data.length
  ) {
    return out;
  }
  // Count the set bits (threads): rows are padded to 4-byte boundaries.
  let ones = 0;
  const rowBytes = Math.ceil(width / 8);
  const rowStride = Math.ceil(rowBytes / 4) * 4;
  for (let y = 0; y < height; y++) {
    for (let b = 0; b < rowBytes; b++) {
      const byte = view.getUint8(dataAt + y * rowStride + b);
      for (let bit = 0; bit < 8 && b * 8 + bit < width; bit++) {
        ones += (byte >> (7 - bit)) & 1;
      }
    }
  }
  const coverage = ones / (width * height);
  const thread = hexOf(fill[0].match(/\scolor2="#?([0-9A-Fa-f]{6})"/)) ?? "000000";
  const gap = color ?? "FFFFFF";
  const chan = (t: string, g: string, i: number): number =>
    Math.round(
      coverage * parseInt(thread.slice(i * 2, i * 2 + 2), 16) +
        (1 - coverage) * parseInt(gap.slice(i * 2, i * 2 + 2), 16),
    );
  return {
    color: [0, 1, 2]
      .map((i) => chan(thread, gap, i).toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase(),
  };
}

/** One side of the projected w:pgBorders (see {@link ProjectedPageBorders}). */
function projectPageBorderSide(
  v: unknown,
  themeColors?: ProjectContext["themeColors"],
): ProjectedPageBorder | undefined {
  if (!isRecord(v)) return undefined;
  const style = str(v.style);
  // nil/none explicitly paint nothing; an absent side is simply not rendered.
  if (!style || style === "nil" || style === "none") return undefined;
  const size = num(v.size);
  return {
    style,
    // w:sz counts 1/8 pt; Word's default 4 = 0.5 pt ≈ 0.67 px.
    widthPx: size != null ? eighthPtToPx(size) : eighthPtToPx(4),
    color: resolveThemedColor(v, themeColors),
    spacePt: num(v.space),
  };
}

/** Project a section's w:pgBorders for painting: per-side strokes, the pages
 *  that paint them, and the offset reference (page edge vs text margin). */
export function projectPageBorders(
  properties: unknown,
  themeColors?: ProjectContext["themeColors"],
): ProjectedPageBorders | undefined {
  const raw =
    isRecord(properties) && isRecord(properties.pageBorders)
      ? (properties.pageBorders as Rec)
      : null;
  if (!raw) return undefined;
  const borders: ProjectedPageBorders = {
    display: str(raw.display) as ProjectedPageBorders["display"],
    offsetFrom: str(raw.offsetFrom) as ProjectedPageBorders["offsetFrom"],
    behind: raw.zOrder === "back" || undefined,
    top: projectPageBorderSide(raw.top, themeColors),
    right: projectPageBorderSide(raw.right, themeColors),
    bottom: projectPageBorderSide(raw.bottom, themeColors),
    left: projectPageBorderSide(raw.left, themeColors),
  };
  const hasSide = borders.top || borders.right || borders.bottom || borders.left;
  return hasSide ? borders : undefined;
}

/** Project a section's w:lnNumType for painting: the count stride, the
 *  restart number, what resets the counter, and the margin gap (w:distance
 *  twips → px; omitted → null, the auto placement the painter centers in the
 *  left margin — Word's behavior when w:distance is absent). */
export function projectLineNumbers(properties: unknown): ProjectedLineNumbers | undefined {
  const raw =
    isRecord(properties) && isRecord(properties.lineNumberType)
      ? (properties.lineNumberType as Rec)
      : null;
  if (!raw) return undefined;
  const distance = measureTwip(raw.distance);
  return {
    countBy: num(raw.countBy) ?? 1,
    start: num(raw.start) ?? 1,
    restart: raw.restart === "continuous" || raw.restart === "newSection" ? raw.restart : "newPage",
    distancePx: distance == null ? null : twipToPx(distance),
  };
}

/** Project a section's w:pgNumType for the PAGE field: the restart number and
 *  the w:numFmt token the numbers render in. Absent or empty projects to
 *  undefined (decimal numbers continuing the previous section). */
export function projectPageNumbering(properties: unknown): ProjectedPageNumbering | undefined {
  const raw =
    isRecord(properties) && isRecord(properties.pageNumberType)
      ? (properties.pageNumberType as Rec)
      : null;
  if (!raw) return undefined;
  const start = num(raw.start);
  const format = str(raw.format);
  if (start == null && !format) return undefined;
  return {
    ...(start != null ? { start } : {}),
    ...(format ? { format } : {}),
  };
}

/** Project a section's w:cols for the flow: the column count, the gap
 *  (w:space twips → px, Word's default 720), the separator line flag, and
 *  explicit per-column widths (w:col children, twips → px) when the widths
 *  are unequal. Absent/1-column sections project to undefined. */
export function projectColumns(properties: unknown): ProjectedColumns | undefined {
  const raw =
    isRecord(properties) && isRecord(properties.columns) ? (properties.columns as Rec) : null;
  if (!raw) return undefined;
  const count = num(raw.count) ?? 1;
  if (count <= 1) return undefined;
  const children = Array.isArray(raw.children)
    ? raw.children.filter(isRecord).map((col) => twipToPx(measureTwip(col.width) ?? 0))
    : [];
  return {
    count,
    spacePx: twipToPx(measureTwip(raw.space) ?? 720),
    separate: raw.separate === true,
    equalWidth: raw.equalWidth !== false,
    columnsPx: raw.equalWidth === false && children.length > 0 ? children : undefined,
  };
}
