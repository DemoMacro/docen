// Paragraph projection: one LayoutParagraph out of the full style cascade
// (direct → style chain → docDefaults) — spacing, indent, tab stops,
// borders, shading, the numbering marker, and the inline run walk.

import {
  ptToPx,
  twipToPx,
  type LayoutInline,
  type LayoutDrawing,
  type LayoutDrawingLine,
  type LayoutDrawingMember,
  type LayoutLineHeight,
  type LayoutParagraph,
  type LayoutParagraphBorderEdge,
  type LayoutSpacing,
  type LayoutTabStop,
  type LayoutTextStyle,
} from "@docen/layout";

import { resolveThemedColor } from "../extensions/utils";
import type { ProjectContext } from "./context";
import { projectDrawings } from "./drawing";
import {
  childRunsOf,
  eighthPtToPx,
  isRecord,
  measureTwip,
  num,
  str,
  type BodyParagraph,
  type Rec,
} from "./guards";
import { BUILTIN_BULLET_LEVEL, formatListNumber } from "./numbering";
import { projectRuns } from "./runs";
import {
  alignOf,
  docDefaultsOf,
  fontAttr,
  kerningEnabled,
  pick,
  runStyleOf,
  styleChainOf,
  toFamily,
  type FontAttr,
} from "./styles";

// ── paragraph projection ──

function toLineHeight(line: number | undefined, rule: unknown): LayoutLineHeight | undefined {
  if (line == null) return undefined;
  if (rule === "exact") return { rule: "exact", px: twipToPx(line) };
  if (rule === "atLeast") return { rule: "atLeast", px: twipToPx(line) };
  return { rule: "multiple", factor: line / 240 };
}

/** office-open 0.15.1 parses ST_DecimalNumber `w:lines` as a string; accept
 *  both until docen moves to the fixed parser. */
function dropCapLines(frame: Rec): number | undefined {
  const parsed = num(frame.lines) ?? Number(str(frame.lines));
  if (parsed != null && Number.isFinite(parsed) && parsed > 0) return parsed;
  return str(frame.dropCap) ? 1 : undefined;
}

/** A drop cap's framePr omits w/w:h: Word sizes the frame from the enlarged
 *  cap's line box. `w:lines` selects that cap size when authored; projection
 *  therefore uses the resolved cap run, not the following body-line pitch. */
function dropCapSize(
  frame: Rec,
  inner: LayoutParagraph,
): { width: number; height: number } | undefined {
  const lines = dropCapLines(frame);
  if (!lines || lines <= 0) return undefined;
  let units = 0;
  for (const item of inner.inline) {
    if (item.kind !== "text") continue;
    for (const char of item.text) {
      const code = char.codePointAt(0) ?? 0;
      if (code >= 0x2e80) units += 1;
      else if ("iIlj.,:;'|!".includes(char)) units += 0.33;
      else if ("mMW".includes(char)) units += 0.95;
      else if (char >= "A" && char <= "Z") units += 0.62;
      else if (char === " ") units += 0.3;
      else units += 0.52;
    }
  }
  const capSize = inner.inline.find((item) => item.kind === "text")?.style.sizePx ?? ptToPx(12);
  return {
    width: units * capSize,
    height: capSize * 0.7,
  };
}

/** A paragraph text frame (w:framePr) is an absolutely positioned box, not
 *  flow content. Reusing the drawing pipeline gives it page/margin anchoring,
 *  wrapping and the same text-box painter as DrawingML shapes. */
function frameDrawing(frame: Rec, inner: LayoutParagraph): LayoutDrawing | undefined {
  const widthTw = measureTwip(frame.width);
  const heightTw = measureTwip(frame.height);
  const dropCap = str(frame.dropCap);
  const derived = dropCap ? dropCapSize(frame, inner) : undefined;
  const widthPx = widthTw == null ? derived?.width : twipToPx(widthTw);
  const heightPx = heightTw == null ? derived?.height : twipToPx(heightTw);
  const position = isRecord(frame.position) ? frame.position : {};
  const anchor = isRecord(frame.anchor) ? frame.anchor : {};
  if (widthPx == null || heightPx == null) return undefined;
  const px = (tw: number | undefined): number | undefined =>
    tw == null ? undefined : twipToPx(tw);
  const space = (axis: "horizontal" | "vertical"): number | undefined => {
    if (typeof frame.space === "number") return frame.space;
    if (!isRecord(frame.space)) return undefined;
    return measureTwip(frame.space[axis]);
  };
  const horizontalSpace = px(space("horizontal")) ?? 0;
  const horizontal = str(anchor.horizontal);
  const vertical = str(anchor.vertical);
  const alignment = isRecord(frame.alignment) ? frame.alignment : {};
  const horizontalAlign = str(alignment.x);
  const verticalAlign = str(alignment.y);
  const toHorizontalAlign = (value: string | undefined): "left" | "center" | "right" | undefined =>
    value === "left" || value === "center" || value === "right" || value === "inside"
      ? value === "inside"
        ? "left"
        : value
      : undefined;
  const toVerticalAlign = (value: string | undefined): "top" | "center" | "bottom" | undefined =>
    value === "top" || value === "center" || value === "bottom"
      ? value
      : value === "inline"
        ? "top"
        : undefined;
  const border =
    inner.borders?.bottom ?? inner.borders?.top ?? inner.borders?.left ?? inner.borders?.right;
  const line: LayoutDrawingLine | undefined =
    border && border.style !== "nil" && border.style !== "none" && border.px
      ? { px: border.px, color: border.color }
      : undefined;
  const member: LayoutDrawingMember = {
    kind: "textBox",
    x: 0,
    y: 0,
    width: widthPx,
    height: heightPx,
    // framePr's width bounds the text area and side border spacing expands
    // outside it; vertical spacing remains inside the declared height.
    insets: {
      left: 0,
      right: 0,
      top: (px(space("vertical")) ?? 0) + (line?.px ?? 0),
      bottom: (px(space("vertical")) ?? 0) + (line?.px ?? 0),
    },
    line,
    blocks: [{ ...inner, borders: undefined }],
  };
  return {
    anchor: {
      horizontal: {
        relative: horizontal === "page" ? "page" : "column",
        ...(toHorizontalAlign(horizontalAlign)
          ? { align: toHorizontalAlign(horizontalAlign) }
          : { offsetPx: px(measureTwip(position.x)) }),
      },
      vertical: {
        relative: vertical === "page" ? "page" : vertical === "margin" ? "topMargin" : "paragraph",
        ...(toVerticalAlign(verticalAlign)
          ? { align: toVerticalAlign(verticalAlign) }
          : { offsetPx: px(measureTwip(position.y)) }),
      },
    },
    width: widthPx,
    height: heightPx,
    members: [member],
    ...(dropCap && horizontalSpace > 0
      ? { distances: { left: horizontalSpace, right: horizontalSpace } }
      : {}),
    wrap:
      frame.wrap === "notBeside"
        ? "topAndBottom"
        : frame.wrap === "none"
          ? undefined
          : frame.wrap === "around" ||
              frame.wrap === "auto" ||
              frame.wrap === "tight" ||
              frame.wrap === "through"
            ? "square"
            : undefined,
    distances: {
      left: px(space("horizontal")),
      right: px(space("horizontal")),
      top: px(space("vertical")),
      bottom: px(space("vertical")),
    },
  };
}

export function projectParagraph(p: BodyParagraph, ctx: ProjectContext): LayoutParagraph {
  if (isRecord(p) && isRecord(p.frame)) {
    const inner = projectParagraph({ ...p, frame: undefined }, ctx);
    const drawing = frameDrawing(p.frame, inner);
    if (drawing) {
      return {
        ...inner,
        inline: [],
        drawings: [drawing],
        spacing: { beforePx: 0, afterPx: 0, lineHeight: { rule: "exact", px: 0 } },
        borders: undefined,
      };
    }
  }
  const pPr: Rec = isRecord(p) ? p : {};
  const styleId = str(pPr.style) ?? str(pPr.heading);
  const chain = styleChainOf(ctx.styles, styleId);
  const chainPPr: Rec = chain.paragraph;
  const chainRPr: Rec = chain.run;
  const docDefaults = docDefaultsOf(ctx.styles);
  const docPPr: Rec = isRecord(docDefaults.paragraph) ? docDefaults.paragraph : {};
  const docRPr: Rec = isRecord(docDefaults.run) ? docDefaults.run : {};

  // ¶-mark strut: direct rPr, else style chain run over docDefaults.
  const markRun: Rec = isRecord(pPr.run) ? pPr.run : {};
  const markSize = num(markRun.size);
  const isNoteStyle = styleId === "FootnoteText" || styleId === "EndnoteText";
  const chainSizeRaw = num(chainRPr.size);
  const chainSize = isNoteStyle && chainSizeRaw === 20 ? 10 : chainSizeRaw;
  const markSizePt = markSize ?? chainSize ?? num(docRPr.size) ?? (isNoteStyle ? 10 : 12);
  const defFont: FontAttr = fontAttr(chainRPr.font) ?? fontAttr(docRPr.font) ?? null;
  // The paragraph's default run style — every field cascades from the style
  // chain over docDefaults (Word's effective-rPr resolution), so a style's
  // color/underline/strikethrough reach runs that carry no rPr of their own,
  // exactly as bold/italic already did.
  const chainDefRun = runStyleOf({ ...docRPr, ...chainRPr }, ctx.themeColors);
  const defaultTextStyle: LayoutTextStyle = {
    family: toFamily(null, defFont, ctx.themeFonts) ?? {},
    sizePx: ptToPx(markSizePt),
    kerning: kerningEnabled(chainDefRun.kerningThresholdPt, markSizePt),
    hidden: chainDefRun.hidden,
    bold: chainDefRun.bold,
    italic: chainDefRun.italic,
    color: chainDefRun.color,
    allCaps: chainDefRun.allCaps,
    smallCaps: chainDefRun.smallCaps,
    underline: chainDefRun.underline,
    strikethrough: chainDefRun.strikethrough,
    letterSpacingPx:
      chainDefRun.characterSpacingTw != null ? twipToPx(chainDefRun.characterSpacingTw) : undefined,
  };

  // Spacing/indent cascade: direct attr wins per-field, else chain, else docDefaults.
  const direct: Rec = isRecord(pPr.spacing) ? pPr.spacing : {};
  const styleSp: Rec = isRecord(chainPPr.spacing) ? chainPPr.spacing : {};
  const tableSp: Rec = isRecord(ctx.tableStyleParagraph?.spacing)
    ? ctx.tableStyleParagraph.spacing
    : {};
  const docSp: Rec = isRecord(docPPr.spacing) ? docPPr.spacing : {};
  // Word's *Lines spacing unit (hundredths of a line) beats its twip twin and
  // resolves against one line — the grid pitch on a gridded page, else the
  // single-spaced line height. The pitch lives in the section projection, so
  // the approximation here rides the engine's empirical single-line factor
  // (the DengXian word ratio) over the paragraph's default run size.
  const spacingPx = (linesKey: string, twipKey: string): number => {
    const lines = num(pick([direct, styleSp, tableSp, docSp], linesKey));
    if (lines != null) return (lines / 100) * defaultTextStyle.sizePx * 1.4;
    return twipToPx(measureTwip(pick([direct, styleSp, tableSp, docSp], twipKey)) ?? 0);
  };
  const spacing: LayoutSpacing = {
    beforePx: spacingPx("beforeLines", "before"),
    afterPx: spacingPx("afterLines", "after"),
    lineHeight: toLineHeight(
      measureTwip(pick([direct, styleSp, tableSp, docSp], "line")),
      pick([direct, styleSp, tableSp, docSp], "lineRule"),
    ),
  };

  const dInd: Rec = isRecord(pPr.indent) ? pPr.indent : {};
  const sInd: Rec = isRecord(chainPPr.indent) ? chainPPr.indent : {};
  const docInd: Rec = isRecord(docPPr.indent) ? docPPr.indent : {};
  const ind = (key: string): unknown => pick([dInd, sInd, docInd], key);

  // Numbering: the paragraph's own numPr wins, else the style chain's. The
  // level's indent fills gaps the paragraph left unset (Word: direct w:ind
  // overrides w:lvl's); the level's marker (bullet glyph or its live counter)
  // prepends + a tab hop to the body-text start. A `bullet {level}` paragraph
  // (no numbering definition) resolves against the built-in bullet table.
  const numRef: Rec | null = isRecord(pPr.numbering)
    ? pPr.numbering
    : isRecord(chainPPr.numbering)
      ? chainPPr.numbering
      : null;
  const numReference = numRef ? str(numRef.reference) : undefined;
  const numLevelIndex = num(numRef?.level) ?? 0;
  const levels = numReference ? ctx.numberings.get(numReference) : undefined;
  const bulletLevel = isRecord(pPr.bullet) ? (num(pPr.bullet.level) ?? 0) : undefined;
  const level =
    levels?.[numLevelIndex] ??
    (bulletLevel != null && !numRef ? BUILTIN_BULLET_LEVEL(bulletLevel) : undefined);

  // Indent cascade: direct w:ind > the numbering level's w:ind > style chain
  // > docDefaults. The level beating the style is Word's rule — applying a
  // list re-indents styled paragraphs (ListParagraph's 720tw must not pin
  // every level to level 0's indent). Char-unit attributes beat their twip
  // twins, w:start/w:end are the modern names of w:left/w:right (Word reads
  // each pair as one slot), and w:hanging is firstLine's negative twin
  // winning the pair within a tier — the engine takes it as a negative first
  // line (line 0 starts LEFT of the indent, where a list marker sits).
  const charsPx = (v: unknown): number | undefined => {
    const n = num(v);
    return n != null && n > 0 ? (n / 100) * defaultTextStyle.sizePx : undefined;
  };
  const twPx = (v: unknown): number | undefined => {
    const t = measureTwip(v);
    return t != null ? twipToPx(t) : undefined;
  };
  const directLeftPx = charsPx(dInd.leftChars ?? dInd.startChars) ?? twPx(dInd.left ?? dInd.start);
  const levelLeftPx = level?.leftTw != null ? twipToPx(level.leftTw) : undefined;
  const styleLeftPx =
    charsPx(pick([sInd, docInd], "leftChars") ?? pick([sInd, docInd], "startChars")) ??
    twPx(pick([sInd, docInd], "left") ?? pick([sInd, docInd], "start"));
  const firstLinePx = (() => {
    const directHanging = charsPx(dInd.hangingChars) ?? twPx(dInd.hanging);
    if (directHanging != null) return -directHanging;
    const directTw = twPx(dInd.firstLine);
    if (directTw != null) return directTw;
    const directChars = charsPx(dInd.firstLineChars);
    if (directChars != null) return directChars;
    if (level?.hangingTw != null && level.hangingTw > 0) return -twipToPx(level.hangingTw);
    const styleHanging =
      charsPx(pick([sInd, docInd], "hangingChars")) ?? twPx(pick([sInd, docInd], "hanging"));
    if (styleHanging != null) return -styleHanging;
    const styleTw = twPx(pick([sInd, docInd], "firstLine"));
    if (styleTw != null) return styleTw;
    return charsPx(pick([sInd, docInd], "firstLineChars"));
  })();
  const rightPx =
    charsPx(dInd.rightChars ?? dInd.endChars) ??
    twipToPx(measureTwip(ind("right") ?? ind("end")) ?? 0);
  const bidirectional = pick([pPr, chainPPr, docPPr], "bidirectional") === true;
  const indent = {
    leftPx: directLeftPx ?? levelLeftPx ?? styleLeftPx ?? undefined,
    rightPx: rightPx || undefined,
    firstLinePx,
  };

  // Tab stops: twips from the content-box left edge → px from the TEXT-box
  // edge (the engine measures x from the left indent). "decimal" renders as
  // left for now; the exotic bar/clear/end kinds carry no box.
  const tabStopValue =
    pick([pPr], "tabStops") ?? level?.tabStops ?? pick([chainPPr, docPPr], "tabStops");
  const tabStops: LayoutTabStop[] | undefined = Array.isArray(tabStopValue)
    ? tabStopValue.flatMap((ts) => {
        if (!isRecord(ts)) return [];
        const positionPx = measureTwip(ts.positionTw ?? ts.position);
        if (positionPx == null) return [];
        const type =
          ts.type === "right" ? "right" : ts.type === "center" ? "center" : ("left" as const);
        const leader =
          ts.leader === "dot" ||
          ts.leader === "heavy" ||
          ts.leader === "hyphen" ||
          ts.leader === "middleDot" ||
          ts.leader === "underscore"
            ? ts.leader
            : undefined;
        return [{ positionPx: twipToPx(positionPx) - (indent.leftPx ?? 0), type, leader }];
      })
    : undefined;

  // Paragraph borders (w:pBdr): direct, else the style chain's.
  const bRec: Rec = isRecord(pPr.border)
    ? pPr.border
    : isRecord(chainPPr.border)
      ? chainPPr.border
      : {};
  const borderEdge = (v: unknown): LayoutParagraphBorderEdge | undefined => {
    if (!isRecord(v)) return undefined;
    const size = num(v.size);
    const space = num(v.space);
    return {
      style: typeof v.style === "string" ? v.style : undefined,
      px: size != null ? eighthPtToPx(size) : undefined,
      color: resolveThemedColor(v, ctx.themeColors),
      spacePx: space != null ? ptToPx(space) : undefined,
    };
  };
  const borders = {
    top: borderEdge(bRec.top),
    right: borderEdge(bRec.right),
    bottom: borderEdge(bRec.bottom),
    left: borderEdge(bRec.left),
  };
  // Paragraph shading (w:shd): direct, else the style chain's — same
  // direct-else-chain as borders; the fill gate mirrors the cell projection.
  const shdRec: Rec = isRecord(pPr.shading)
    ? pPr.shading
    : isRecord(chainPPr.shading)
      ? chainPPr.shading
      : {};
  const shadingFill =
    shdRec.type !== "nil"
      ? (resolveThemedColor({ ...shdRec, themeColor: shdRec.themeFill }, ctx.themeColors) ??
        (typeof shdRec.fill === "string" && shdRec.fill !== "auto" ? shdRec.fill : undefined))
      : undefined;

  // The list marker: a bullet emits its glyph; a numbered level advances its
  // counter (resetting deeper levels) and substitutes %k in w:lvlText with the
  // formatted counter of level k-1 — "%1.%2" at level 1 → "2.3".
  const marker: {
    inline: LayoutInline[];
    number?: string;
    fullNumber?: string;
    fullNumberWithoutText?: string;
  } = (() => {
    if (!level) return { inline: [], number: undefined, fullNumber: undefined };
    if (level.format === "bullet") {
      return {
        inline: level.text
          ? [
              { kind: "text", text: level.text, style: defaultTextStyle, synthetic: true },
              { kind: "tab" },
            ]
          : [],
        number: undefined,
        fullNumber: undefined,
        fullNumberWithoutText: undefined,
      };
    }
    if (level.format === "none" || !numReference)
      return {
        inline: [],
        number: undefined,
        fullNumber: undefined,
        fullNumberWithoutText: undefined,
      };
    const counters = ctx.listCounters.get(numReference) ?? [];
    ctx.listCounters.set(numReference, counters);
    for (let index = 0; index < numLevelIndex; index += 1) {
      if (counters[index] == null) counters[index] = levels?.[index]?.start ?? 1;
    }
    counters[numLevelIndex] = (counters[numLevelIndex] ?? (level.start ?? 1) - 1) + 1;
    counters.length = numLevelIndex + 1;
    // An ancestor not yet reached in document order is still displayed at its
    // own w:start (Word's first "10.1" proves the parent began at 10, not 1).
    const displayedCounter = (index: number): number =>
      counters[index] ?? levels?.[index]?.start ?? 1;
    const markerTemplate = level.text ?? "%1.";
    const replaceLevel = (_: string, k: string): string => {
      const idx = Number(k) - 1;
      const lvl = levels?.[idx];
      return formatListNumber(lvl?.format ?? level.format, displayedCounter(idx));
    };
    const marker = markerTemplate.replace(/%([1-9])/g, replaceLevel);
    let fullNumberWithoutText = "";
    let literalEnd = 0;
    for (const match of markerTemplate.matchAll(/%([1-9])/g)) {
      const start = match.index ?? 0;
      fullNumberWithoutText += markerTemplate
        .slice(literalEnd, start)
        .replace(/[^\p{P}\p{S}]+/gu, "");
      fullNumberWithoutText += replaceLevel(match[0], match[1]!);
      literalEnd = start + match[0].length;
    }
    fullNumberWithoutText += markerTemplate.slice(literalEnd).replace(/[^\p{P}\p{S}]+/gu, "");
    fullNumberWithoutText = fullNumberWithoutText.trim();
    const suffix = level.suffix ?? "tab";
    const markerText = suffix === "space" ? `${marker} ` : marker;
    const markerInline: LayoutInline[] = [
      { kind: "text", text: markerText, style: defaultTextStyle, synthetic: true },
    ];
    if (suffix === "tab") markerInline.push({ kind: "tab" });
    return {
      inline: markerInline,
      number: formatListNumber(level.format, displayedCounter(numLevelIndex)),
      fullNumber: marker.replace(/[.。]+$/u, ""),
      fullNumberWithoutText: fullNumberWithoutText.replace(/[.。]+$/u, ""),
    };
  })();

  const runs: readonly unknown[] = childRunsOf(p);
  const drawings = projectDrawings(runs, ctx);
  const inline = projectRuns(runs, chainRPr, docRPr, defaultTextStyle, ctx);
  return {
    kind: "paragraph",
    inline: marker.inline.length ? marker.inline.concat(inline) : inline,
    styleId,
    ...(marker.number
      ? {
          paragraphNumber: marker.number,
          paragraphNumberFull: marker.fullNumber,
          paragraphNumberFullWithoutText: marker.fullNumberWithoutText,
        }
      : {}),
    contextualSpacing: pick([pPr, chainPPr], "contextualSpacing") === true,
    drawings: drawings.length > 0 ? drawings : undefined,
    spacing,
    indent,
    tabStops: tabStops && tabStops.length > 0 ? tabStops : undefined,
    defaultTabStopPx: ctx.defaultTabStopPx,
    borders: borders.top || borders.right || borders.bottom || borders.left ? borders : undefined,
    shadingFill,
    markSizePx: markSize != null ? ptToPx(markSize) : undefined,
    defaultTextStyle,
    snapToGrid: typeof pPr.snapToGrid === "boolean" ? pPr.snapToGrid : null,
    align:
      alignOf(pick([pPr, chainPPr, docPPr], "alignment"), bidirectional) ??
      (bidirectional ? "right" : undefined),
    bidirectional,
    keepLines: pPr.keepLines === true || chainPPr.keepLines === true,
    keepNext: pPr.keepNext === true || chainPPr.keepNext === true,
    widowControl: pick([pPr, chainPPr], "widowControl") !== false,
    pageBreakBefore: pPr.pageBreakBefore === true || chainPPr.pageBreakBefore === true,
    suppressLineNumbers: pPr.suppressLineNumbers === true || chainPPr.suppressLineNumbers === true,
  };
}
