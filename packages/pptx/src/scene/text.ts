// Shape text projection: a bodyPr's paragraphs as the layout paragraphs the
// painter stacks, with Word-compatible run/paragraph defaults.

import type { ThemeColors } from "@docen/core/geometry";
import {
  EMU_PER_PX,
  formatNumber,
  ptToPx,
  type FontMetrics,
  type LayoutInline,
  type LayoutParagraph,
  type LayoutTextStyle,
} from "@docen/layout";
import type {
  BulletOptions,
  RunFont,
  TextBodyOptions,
  TextCharacterPropertiesOptions,
  TextFont,
  TextParagraphPropertiesOptions,
} from "@office-open/core/drawing";
import type { ColorMappingOptions, FormatSchemeOptions } from "@office-open/core/theme";

import { mathInline } from "./math";
import { shapeFillOf } from "./shape-fill";
import type { TableStyleRegions } from "./table-style";

// TextAlignment → the layout's align tokens: justify's spellings land on
// "both", the distributed pair on "distribute".
const ALIGN_MAP = {
  left: "left",
  center: "center",
  right: "right",
  justify: "both",
  lowJustification: "both",
  distribute: "distribute",
  thaiDistributed: "distribute",
} as const;

// PowerPoint's default run size (a:sz 1800) and face (the theme minor font —
// master/lstStyle defaults are a batch gap; every run carries explicit props
// in common decks).
const DEFAULT_FAMILY = "Calibri";
const DEFAULT_SIZE_PX = ptToPx(18);

// A fresh bullet's indents (a:pPr @marL 342900 / @indent −342900 — 0.375"
// hanging); each @lvl level deepens both by 0.5". These also apply when the
// paragraph carries a bullet but no explicit marL/indent.
const BULLET_MARL_EMU = 342900;
const LEVEL_STEP_EMU = 457200;

// a:buAutoNum scheme → the layout formatter's (w:numFmt) word list + suffix.
// Unlisted schemes keep PowerPoint's plain "N." look through the default.
const AUTONUM_FORMATS: ReadonlyMap<string, [format: string, suffix: string]> = new Map([
  ["arabicPeriod", ["decimal", "."]],
  ["arabicPlain", ["decimal", ""]],
  ["arabicParenR", ["decimal", ")"]],
  ["arabicParenBoth", ["decimal", ")"]],
  ["alphaLcPeriod", ["lowerLetter", "."]],
  ["alphaUcPeriod", ["upperLetter", "."]],
  ["alphaLcParenR", ["lowerLetter", ")"]],
  ["alphaUcParenR", ["upperLetter", ")"]],
  ["alphaLcParenBoth", ["lowerLetter", ")"]],
  ["alphaUcParenBoth", ["upperLetter", ")"]],
  ["romanLcPeriod", ["lowerRoman", "."]],
  ["romanUcPeriod", ["upperRoman", "."]],
  ["romanLcParenR", ["lowerRoman", ")"]],
  ["romanUcParenBoth", ["upperRoman", ")"]],
  ["ea1ChsPeriod", ["chineseCounting", "."]],
  ["ea1ChsPlain", ["chineseCounting", ""]],
]);

const ICON_FONT_BULLETS = new Map([
  ["f06c", "⚫"],
  ["f0b7", "•"],
]);

const autonumMarkerOf = (format: string | undefined, n: number): string => {
  const [fmt, suffix] = AUTONUM_FORMATS.get(format ?? "arabicPeriod") ?? ["decimal", "."];
  return formatNumber(fmt, n) + suffix;
};

/** Slide-level values needed to evaluate a field when its cached text is
 *  stale; all values are optional so standalone bodies keep using their cache. */
export interface TextFieldContext {
  slideNumber?: number;
  slideCount?: number;
  now?: Date;
  /** Theme color slots (accent1…); table styles resolve schemeClr fills. */
  themeColors?: ThemeColors;
  formatScheme?: FormatSchemeOptions;
  /** The font scheme's faces; +mn/+mj run-font tokens resolve through it. */
  themeFonts?: ThemeFonts;
  /** The master's clrMap; shape fills resolve short scheme tokens through it. */
  colorMapping?: ColorMappingOptions;
  /** The presentation's custom table styles (p:tblStyleLst), keyed by
   * upper-cased style GUID. */
  tableStyles?: Record<string, TableStyleRegions>;
  /** The layout metrics table auto-height uses before painting. */
  metrics?: FontMetrics;
  /** Embedded picture-bullet sources keyed by `sourcePath\0rId`. */
  pictureBulletSources?: ReadonlyMap<string, PictureBulletSource>;
  /** Relationship owner for the text body currently being projected. */
  pictureBulletSourcePath?: string;
  /** Relationship owners for top-level children in one source part. */
  pictureBulletSourcePaths?: ReadonlyMap<number, string | undefined>;
}

export interface PictureBulletSource {
  /** Source width ÷ height; a dimensionless image falls back to 1. */
  aspect: number;
  /** A browser-decodable data URL. */
  src: string;
}

/** A body's paragraphs as projected blocks; the paragraph shape (not the
 *  LayoutBlock union) so consumers read align/spacing directly. */
export function textBlocks(
  body: TextBodyOptions,
  context: TextFieldContext = {},
): LayoutParagraph[] {
  const paragraphs = body.paragraphs ?? (body.text != null ? [body.text] : []);
  const autofit = body.bodyProperties?.normAutofit;
  const fontScale = (autofit?.fontScale ?? 100000) / 100000;
  const spacingReduction = (autofit?.lnSpcReduction ?? 0) / 1000;
  // Live autonumbering counters, keyed by scheme; a non-list paragraph
  // breaks every run (PowerPoint restarts the series after plain text).
  const counters = new Map<string, number>();
  return paragraphs.map((p, paragraphIndex) => {
    const para = typeof p === "string" ? { text: p } : p;
    const explicit = para.properties;
    const props = mergeParagraphProperties(
      explicit,
      inheritedParagraphProperties(body, explicit?.indentLevel ?? 0),
    );
    const styleOf = (run?: TextCharacterPropertiesOptions): LayoutTextStyle => {
      const style = runStyle(run, context, props);
      return { ...style, sizePx: style.sizePx * fontScale };
    };
    const defaultStyle = styleOf();
    const previousParagraph = paragraphIndex === 0 ? undefined : paragraphs[paragraphIndex - 1];
    const previousProperties =
      typeof previousParagraph === "string"
        ? {}
        : mergeParagraphProperties(
            previousParagraph?.properties,
            inheritedParagraphProperties(body, previousParagraph?.properties?.indentLevel ?? 0),
          );
    const spaceAfterPx = ptToPx(props.spaceAfter ?? 0);
    const previousSpaceAfterPx = ptToPx(previousProperties.spaceAfter ?? 0);
    const inline: LayoutInline[] = [];
    const kids = para.children ?? (para.text != null ? [para.text] : []);
    for (const kid of kids) {
      if (typeof kid === "string") {
        inline.push({ kind: "text", text: kid, style: defaultStyle });
      } else if ("break" in kid) {
        inline.push({ kind: "break" });
      } else if ("type" in kid) {
        inline.push({
          kind: "text",
          text: fieldTextOf(kid.type, kid.text, context),
          style: styleOf(kid.properties),
        });
      } else {
        if ("content" in kid) {
          inline.push(mathInline(kid.content, defaultStyle));
          continue;
        }
        inline.push({ kind: "text", text: kid.text ?? "", style: styleOf(kid) });
      }
    }
    // The bullet/number marker rides the inline stream the docx projection's
    // numbering does — a synthetic glyph + tab hop to the body-text start,
    // with the hanging indent putting the marker left of that start. Its
    // style follows the paragraph's first text run.
    const firstRun = inline.find(
      (part): part is Extract<LayoutInline, { kind: "text" }> => part.kind === "text",
    );
    const marker = markerInline(
      props,
      firstRun?.style ?? defaultStyle,
      counters,
      context,
      fontScale,
    );
    if (marker) inline.unshift(...marker);
    const level = (props.indentLevel ?? 0) * LEVEL_STEP_EMU;
    const referenceSizePx = Math.max(
      0,
      ...inline.flatMap((part) =>
        part.kind === "text" && part.style.sizePx != null ? [part.style.sizePx] : [],
      ),
      firstRun?.style.sizePx ?? defaultStyle.sizePx,
    );
    const lineSpacingPercent = Math.max(0, (props.lineSpacingPercent ?? 100) - spacingReduction);
    const listEmu = marker ? BULLET_MARL_EMU + level : null;
    const leftEmu = props.marginIndent ?? listEmu;
    const firstEmu = props.indent ?? (listEmu != null ? -listEmu : undefined);
    return {
      kind: "paragraph",
      inline,
      ...(props.alignment ? { align: ALIGN_MAP[props.alignment] } : {}),
      ...(props.spaceBefore != null ||
      props.spaceAfter != null ||
      props.lineSpacingPoints != null ||
      props.lineSpacingPercent != null ||
      spacingReduction !== 0 ||
      inline.length > 0
        ? {
            spacing: {
              // PowerPoint applies a:pPr/a:spcBef between paragraphs, not
              // before a body's first line. Keeping the first value shifts
              // the whole body downward.
              // PowerPoint sums the preceding spaceAfter with this paragraph's
              // spaceBefore; the layout engine collapses adjacent margins, so
              // fold the previous value into before to keep the same visual gap.
              beforePx:
                paragraphIndex === 0 ? 0 : previousSpaceAfterPx + ptToPx(props.spaceBefore ?? 0),
              afterPx: paragraphIndex === paragraphs.length - 1 ? spaceAfterPx : 0,
              ...(props.lineSpacingPoints != null
                ? {
                    lineHeight: {
                      rule: "exact",
                      px: ptToPx(props.lineSpacingPoints),
                    },
                  }
                : {
                    lineHeight: {
                      rule: "exact",
                      px: (referenceSizePx * 1.2 * lineSpacingPercent) / 100,
                    },
                  }),
            },
          }
        : {}),
      ...(leftEmu != null || firstEmu != null
        ? {
            indent: {
              ...(leftEmu != null ? { leftPx: leftEmu / EMU_PER_PX } : {}),
              ...(firstEmu != null ? { firstLinePx: firstEmu / EMU_PER_PX } : {}),
            },
          }
        : {}),
      // An empty paragraph renders as a blank line — the strut keeps its
      // height (the default style supplies the measuring font).
      ...(inline.length === 0 ? { defaultTextStyle: defaultStyle } : {}),
    };
  });
}

function inheritedParagraphProperties(
  body: TextBodyOptions,
  level: number,
): TextParagraphPropertiesOptions | undefined {
  return {
    ...body.listStyle?.defaultParagraph,
    ...body.listStyle?.levels?.[level ?? 0],
  };
}

function mergeParagraphProperties(
  explicit: TextParagraphPropertiesOptions | undefined,
  inherited: TextParagraphPropertiesOptions | undefined,
): TextParagraphPropertiesOptions {
  if (!inherited) return explicit ?? {};
  return {
    ...inherited,
    ...explicit,
    defaultRunProperties: {
      ...inherited.defaultRunProperties,
      ...explicit?.defaultRunProperties,
    },
  };
}

/** Evaluate the two footer fields PowerPoint puts in common decks; unknown or
 *  unevaluated fields keep their cached display text. */
function fieldTextOf(
  type: string,
  cachedText: string | undefined,
  context: TextFieldContext,
): string {
  if (type === "slidenum" && context.slideNumber != null) return String(context.slideNumber);
  if (type === "datetimeFigureOut" && context.now) {
    return `${context.now.getMonth() + 1}/${context.now.getDate()}/${context.now.getFullYear()}`;
  }
  return cachedText ?? "";
}

/** The bullet marker as a synthetic inline pair (glyph + tab hop), or null
 *  when the paragraph carries no live bullet. Non-list paragraphs reset the
 *  autonumber counters. The glyph takes its color/size from the shared
 *  bullet style where present, else from the paragraph's first run. */
function markerInline(
  props: TextParagraphPropertiesOptions | undefined,
  runStyle: LayoutTextStyle,
  counters: Map<string, number>,
  context: TextFieldContext,
  fontScale: number,
): LayoutInline[] | null {
  const bullet: BulletOptions | undefined = props?.bullet;
  if (!bullet) {
    counters.clear();
    return null;
  }
  if (bullet.type === "none") {
    counters.clear();
    return null;
  }
  let text: string;
  if (bullet.type === "autoNum") {
    const key = bullet.format ?? "arabicPeriod";
    const n = (counters.get(key) ?? (bullet.startAt != null ? bullet.startAt - 1 : 0)) + 1;
    counters.set(key, n);
    text = autonumMarkerOf(bullet.format, n);
  } else if (bullet.type === "char") {
    const codePoint = bullet.char?.codePointAt(0)?.toString(16);
    const typeface = typeof bullet.font === "string" ? bullet.font : bullet.font?.typeface;
    text =
      codePoint != null && typeface != null && /^(symbol|wingdings|webdings)$/i.test(typeface)
        ? (ICON_FONT_BULLETS.get(codePoint) ?? bullet.char ?? "•")
        : (bullet.char ?? "•");
  } else if (bullet.type === "picture") {
    const sourceKey = context.pictureBulletSourcePath
      ? `${context.pictureBulletSourcePath}\0${bullet.embed}`
      : undefined;
    const src = sourceKey ? context.pictureBulletSources?.get(sourceKey) : undefined;
    const bulletSizePx =
      bullet.sizePoints != null
        ? ptToPx(bullet.sizePoints) * fontScale
        : bullet.size != null
          ? (runStyle.sizePx * bullet.size) / 100
          : runStyle.sizePx * 0.7;
    const heightPx = bulletSizePx;
    const widthPx = heightPx * (src?.aspect ?? 1);
    if (src) {
      return [
        {
          kind: "picture",
          widthPx,
          heightPx,
          src: src.src,
          marker: true,
        },
        { kind: "tab", toPx: 0 },
      ];
    }
    return null;
  } else {
    return null;
  }
  // buFont/buClr/buSz win over the run when explicit; the "follows text"
  // toggles and an unset dimension keep the run's value.
  const family = bullet.font
    ? familyOf(typeof bullet.font === "string" ? bullet.font : { latin: bullet.font }, context)
    : undefined;
  const style: LayoutTextStyle = {
    ...runStyle,
    ...(family ? { family } : {}),
    ...(bullet.sizePoints != null
      ? { sizePx: ptToPx(bullet.sizePoints) * fontScale }
      : bullet.size != null
        ? { sizePx: (runStyle.sizePx * bullet.size) / 100 }
        : {}),
    ...(typeof bullet.color === "string" ? { color: bullet.color } : {}),
  };
  return [
    { kind: "text", text, style, synthetic: true },
    { kind: "tab", toPx: 0 },
  ];
}

function runStyle(
  rp: TextCharacterPropertiesOptions | undefined,
  context: TextFieldContext,
  paragraph: TextParagraphPropertiesOptions = {},
): LayoutTextStyle {
  const defaults = paragraph.defaultRunProperties;
  const family = familyOf(rp?.font ?? defaults?.font, context);
  // FillOptions (parse emits {type:"solid", color}) — colorOf alone only
  // reads the bare-string/flat-color shapes and would drop every parsed run.
  const fillContext = { themeColors: context.themeColors, colorMapping: context.colorMapping };
  const paint = shapeFillOf(rp?.fill ?? defaults?.fill, 0, 0, fillContext).fill;
  const hyperlinkSlot = context.colorMapping?.hyperlink ?? "hyperlink";
  const color =
    typeof paint === "string"
      ? paint.replace("#", "")
      : rp?.hyperlink || defaults?.hyperlink
        ? (context.themeColors?.[hyperlinkSlot] ?? "467886")
        : undefined;
  const size = rp?.size ?? defaults?.size;
  const hyperlink = rp?.hyperlink ?? defaults?.hyperlink;
  const underline = rp?.underline ?? defaults?.underline ?? (hyperlink ? "single" : undefined);
  return {
    family: family ?? context.themeFonts?.minor?.latin ?? DEFAULT_FAMILY,
    sizePx: size != null ? ptToPx(size) : DEFAULT_SIZE_PX,
    ...((rp?.bold ?? defaults?.bold) ? { bold: true } : {}),
    ...((rp?.italic ?? defaults?.italic) ? { italic: true } : {}),
    ...(underline && underline !== "none" ? { underline: true } : {}),
    ...(rp?.strike === "singleStrike" ||
    rp?.strike === "doubleStrike" ||
    defaults?.strike === "singleStrike" ||
    defaults?.strike === "doubleStrike"
      ? { strikethrough: true }
      : {}),
    ...(color ? { color } : {}),
    ...verticalAlignOf(rp?.baseline),
  };
}

function verticalAlignOf(baseline: number | `${number}%` | `-${number}%` | undefined) {
  if (baseline == null || baseline === 0 || baseline === "0%") return {};
  const value = typeof baseline === "string" ? Number.parseFloat(baseline) : baseline;
  return { verticalAlign: value < 0 ? ("subscript" as const) : ("superscript" as const) };
}

/** A bare string sets latin + ea to the same face; the object form reads
 *  latin first, then eastAsia (each slot is a face string or a full font). */
/** The theme font scheme's faces, keyed the way a:rPr's +mn/+mj tokens
 *  reference them. */
export interface ThemeFonts {
  major?: Partial<Record<"latin" | "eastAsian" | "complexScript", string>>;
  minor?: Partial<Record<"latin" | "eastAsian" | "complexScript", string>>;
}

/** A run's font reference as a real family: the theme tokens (+mn-lt and
 *  friends) resolve through the font scheme — the raw token is no family at
 *  all, and feeding it to CSS measure/paint collapses wrapped lines. */
function familyOf(font: RunFont | undefined, context: TextFieldContext): string | undefined {
  const face = (f: TextFont | undefined): string | undefined =>
    typeof f === "string" ? f || undefined : f?.typeface;
  const reference = typeof font === "string" ? font : (face(font?.latin) ?? face(font?.eastAsia));
  const token = /^\+(mn|mj)-(lt|ea|cs)$/.exec(reference ?? "");
  if (!token) return reference || undefined;
  const collection = token[1] === "mj" ? context.themeFonts?.major : context.themeFonts?.minor;
  const slot = token[2] === "lt" ? "latin" : token[2] === "ea" ? "eastAsian" : "complexScript";
  return collection?.[slot] || undefined;
}
