// Style cascade — direct pPr → style chain → docDefaults — the same
// mergeStyleChain resolution the editor's measure side uses, plus the
// per-run rPr resolution the text runs and the ¶-mark strut build on.

import type { LayoutParagraph, LayoutTextStyle } from "@docen/layout";
import type { StylesOptions } from "@office-open/docx";

import {
  resolveRFonts,
  resolveThemedColor,
  type ThemeColors,
  type ThemeFonts,
} from "../extensions/utils";
import { defaultParagraphStyleId, indexParagraphStyles, mergeStyleChain } from "../style-cascade";
import { isRecord, measureTwip, num, str, type Rec } from "./guards";

// ── style cascade (direct pPr → style chain → docDefaults) ──

/** `default.document` — the docDefaults object (run directly on it, paragraph
 *  props nested one level down under `paragraph`). */
export function docDefaultsOf(styles: StylesOptions | undefined): Rec {
  const doc = styles?.default?.document;
  return isRecord(doc) ? doc : {};
}

/** w:jc (AlignmentType, ST_Jc) → the engine's alignment semantics. The
 *  kashida/thai/numericTab variants (Arabic elongation, Thai word-break
 *  justification, list tab alignment) have no faithful canvas algorithm —
 *  they fall back to the left default until one lands. */
const ALIGN_TO_LAYOUT = {
  left: "left",
  start: "left",
  right: "right",
  end: "right",
  center: "center",
  both: "both",
  distribute: "distribute",
} as const;

/** The merged {run, paragraph} for a style id — the same mergeStyleChain the
 *  editor's measure.ts resolves, so projection and pagination share one
 *  cascade. A style-less paragraph resolves to the default paragraph style
 *  (usually Normal); docDefaults sits UNDER the chain, not in it. */
export function styleChainOf(
  styles: StylesOptions | undefined,
  styleId: string | null | undefined,
) {
  if (!styles) return { run: {}, paragraph: {} };
  return mergeStyleChain(indexParagraphStyles(styles), styleId || defaultParagraphStyleId(styles));
}

export const pick = (layers: Rec[], key: string): unknown => {
  for (const layer of layers) if (layer[key] != null) return layer[key];
  return undefined;
};

/** The cascaded w:jc value → the engine's alignment (undefined → left). */
export function alignOf(jc: unknown, bidirectional = false): LayoutParagraph["align"] {
  if (typeof jc !== "string") return undefined;
  if (jc === "start") return bidirectional ? "right" : "left";
  if (jc === "end") return bidirectional ? "left" : "right";
  return jc in ALIGN_TO_LAYOUT ? ALIGN_TO_LAYOUT[jc as keyof typeof ALIGN_TO_LAYOUT] : undefined;
}

// ── run/style resolution ──

/** OOXML font: string or rFonts {ascii, hAnsi, eastAsia} → engine slots. */
export type FontAttr = string | Rec | null | undefined;

/** An unknown font pick → the FontAttr domain (string or rFonts record). */
export function fontAttr(v: unknown): FontAttr {
  return isRecord(v) || typeof v === "string" ? v : undefined;
}

/** Resolve a font pick against its fallback: a record with no usable slot
 *  (an empty rFonts shell from a round-tripped run) counts as unspecified,
 *  so the chain's face survives instead of shadowing it with empty slots.
 *  Theme-only rFonts (Word's default: minorHAnsi/minorEastAsia with no
 *  literal faces) resolve through the Office default theme table — without
 *  this the canvas falls back to its serif default and every width drifts. */
export function toFamily(
  font: FontAttr,
  def: FontAttr,
  themeFonts?: ThemeFonts,
): LayoutTextStyle["family"] | undefined {
  const f = font ?? def;
  if (typeof f === "string") return f || undefined;
  if (!isRecord(f)) return undefined;
  const resolved = resolveRFonts(f, "zh-CN", themeFonts);
  const inherited = font && def && def !== f ? resolveRFonts(def, "zh-CN", themeFonts) : null;
  const latin = resolved?.ascii ?? str(f.hAnsi) ?? inherited?.ascii ?? undefined;
  const eastAsia = resolved?.eastAsia ?? inherited?.eastAsia ?? undefined;
  return latin || eastAsia ? { latin, eastAsia: eastAsia ?? undefined } : undefined;
}

export interface RunStyle {
  sizePt?: number;
  /** Kerning threshold in points; zero explicitly disables kerning. */
  kerningThresholdPt?: number;
  /** Hidden text (w:vanish) — excluded from layout and paint. */
  hidden?: boolean;
  font?: FontAttr;
  characterSpacingTw?: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  highlight?: string;
  shadingFill?: string;
  underline?: boolean;
  /** w:u pattern token (ST_Underline minus "none") — undefined = single. */
  underlineStyle?: string;
  /** w:u color, hex RRGGBB — undefined = the text color. */
  underlineColor?: string;
  strikethrough?: boolean;
  verticalAlign?: "superscript" | "subscript";
  allCaps?: boolean;
  smallCaps?: boolean;
}

export function kerningEnabled(
  thresholdPt: number | undefined,
  sizePt: number,
): boolean | undefined {
  if (thresholdPt == null) return undefined;
  return thresholdPt > 0 && sizePt >= thresholdPt;
}

/** rPr (a run's own, or the ¶-mark/paragraph default) → resolved fields.
 *  Toggle fields stay three-state: an explicit `w:b w:val="0"` resolves to
 *  false so it BEATS an inherited style bold — folding it to undefined would
 *  let the style chain's bold bleed through (Word: direct > style > doc). */
export function runStyleOf(rPr: Rec, themeColors?: ThemeColors): RunStyle {
  const u = isRecord(rPr.underline) ? rPr.underline : undefined;
  const underline = u ? u.type !== "none" : undefined;
  const underlineStyle = u && str(u.type) && u.type !== "none" ? str(u.type) : undefined;
  const underlineColor = resolveThemedColor(u, themeColors);
  const tri = (v: unknown): boolean | undefined => (v === undefined ? undefined : v === true);
  return {
    sizePt: num(rPr.size),
    kerningThresholdPt: num(rPr.kern),
    hidden: tri(rPr.vanish),
    font: fontAttr(rPr.font),
    characterSpacingTw: measureTwip(rPr.characterSpacing),
    bold: tri(rPr.bold),
    italic: tri(rPr.italic),
    color: resolveThemedColor(
      typeof rPr.color === "string" ? { val: rPr.color } : rPr.color,
      themeColors,
    ),
    highlight: str(rPr.highlight),
    shadingFill: isRecord(rPr.shading)
      ? (resolveThemedColor({ ...rPr.shading, themeColor: rPr.shading.themeFill }, themeColors) ??
        (str(rPr.shading.fill) !== "auto" ? str(rPr.shading.fill) : undefined))
      : undefined,
    underline,
    underlineStyle,
    underlineColor,
    strikethrough:
      rPr.strike === true || rPr.doubleStrike === true
        ? true
        : rPr.strike === false && rPr.doubleStrike === false
          ? false
          : undefined,
    verticalAlign:
      rPr.verticalAlign === "superscript" || rPr.verticalAlign === "subscript"
        ? rPr.verticalAlign
        : undefined,
    allCaps: tri(rPr.allCaps),
    smallCaps: tri(rPr.smallCaps),
  };
}
