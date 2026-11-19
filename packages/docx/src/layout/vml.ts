// Legacy VML helpers shared by inline fallbacks and floating-group layout.

import { ptToPx } from "@docen/layout";

import { num, str, unescapeXml, type Rec } from "./guards";

/** A Word horizontal-rule `v:rect` (`o:hr`). `widthPercent` is integer percent
 * (50 = 50%); its absence means the resolved absolute `widthPx`. */
export interface VmlHorizontalRule {
  widthPx: number;
  widthPercent?: number;
  heightPx: number;
  color?: string;
}

function cssPointPx(value: unknown): number | undefined {
  if (typeof value === "number") return value > 0 ? value : undefined;
  const match = /^([\d.]+)pt$/.exec(typeof value === "string" ? value : "");
  return match ? ptToPx(Number(match[1])) : undefined;
}

/** Recognize a standalone VML horizontal rule; regular `v:rect` boxes return
 * undefined so their absence of textbox content is handled by the caller. */
export function vmlHorizontalRule(value: unknown): VmlHorizontalRule | undefined {
  if (!isRecord(value) || !Array.isArray(value.children)) return undefined;
  const rect = value.children.find((child) => isRecord(child) && isRecord(child.rect))?.rect;
  if (!isRecord(rect) || rect.hr !== true) return undefined;
  const style = isRecord(rect.style) ? rect.style : {};
  const heightPx = cssPointPx(style.height);
  if (heightPx == null) return undefined;

  const percent = num(rect.hrpct);
  const color = str(rect.fillcolor);
  if (percent != null && percent > 0) {
    return { widthPx: 0, widthPercent: percent / 10, heightPx, ...(color ? { color } : {}) };
  }
  const widthPx = cssPointPx(style.width);
  if (widthPx != null) {
    return { widthPx, heightPx, ...(color ? { color } : {}) };
  }
  return { widthPx: 0, widthPercent: 100, heightPx, ...(color ? { color } : {}) };
}

/** Text of every `w:t` inside a `v:textbox`, in document order. */
export function vmlTexts(value: unknown, found: string[] = []): string[] {
  if (!isRecord(value)) return found;
  const textbox = isRecord(value.textbox) ? value.textbox : undefined;
  const content = typeof textbox?.txbxContent === "string" ? textbox.txbxContent : undefined;
  if (content) {
    const text = [...content.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)]
      .map((match) => unescapeXml(match[1] ?? ""))
      .join("");
    if (text) found.push(text);
  }
  for (const child of Object.values(value)) vmlTexts(child, found);
  return found;
}

export interface VmlTextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  sizePx?: number;
}

export interface VmlTextBlock {
  runs: VmlTextRun[];
}

/** Parse the paragraph and run structure retained in a VML textbox's raw XML. */
export function vmlTextBlocks(value: unknown): VmlTextBlock[] {
  const content = textboxContentOf(value);
  if (!content) return [];
  const paragraphs = [...content.matchAll(/<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g)].map(
    (match) => match[1] ?? "",
  );
  const sources = paragraphs.length > 0 ? paragraphs : [content];
  return sources.map((source) => ({ runs: vmlTextRuns(source) }));
}

function vmlTextRuns(xml: string): VmlTextRun[] {
  const runXml = [...xml.matchAll(/<w:r\b[^>]*>([\s\S]*?)<\/w:r>/g)].map((match) => match[1] ?? "");
  const sources = runXml.length > 0 ? runXml : [xml];
  return sources.flatMap((source) => {
    const text = [
      ...source.matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<w:tab\b[^>]*\/>|<w:br\b[^>]*\/>/g),
    ]
      .map((match) =>
        match[1] !== undefined
          ? unescapeXml(match[1])
          : match[0].startsWith("<w:tab")
            ? "\t"
            : "\n",
      )
      .join("");
    if (text === "" && !/<w:t\b/.test(source)) return [];
    const properties = /<w:rPr\b[^>]*>([\s\S]*?)<\/w:rPr>/.exec(source)?.[1] ?? source;
    const color = /<w:color\b[^>]*w:val="([^"]+)"/.exec(properties)?.[1];
    const sizeValue = /<w:sz\b[^>]*w:val="([\d.]+)"/.exec(properties)?.[1];
    const underline = /<w:u\b([^>]*)\/?\s*>/.exec(properties);
    const underlineValue = underline?.[1]?.match(/w:val="([^"]+)"/)?.[1];
    return [
      {
        text,
        ...(xmlOnOff(properties, "b") ? { bold: true } : {}),
        ...(xmlOnOff(properties, "i") ? { italic: true } : {}),
        ...(underline && underlineValue !== "none" ? { underline: true } : {}),
        ...(color && color !== "auto" ? { color: color.replace(/^#/, "") } : {}),
        ...(sizeValue ? { sizePx: ptToPx(Number(sizeValue) / 2) } : {}),
      },
    ];
  });
}

function xmlOnOff(xml: string, name: string): boolean {
  const match = new RegExp(`<w:${name}\\b([^>]*)\\/?\\s*>`).exec(xml);
  if (!match) return false;
  const value = match[1]?.match(/w:val="([^"]+)"/)?.[1];
  return value !== "0" && value !== "false" && value !== "off";
}

/** One DrawingML inline picture embedded in a legacy VML textbox. */
export interface VmlTextboxPicture {
  /** The source relationship placeholder, including its braces. */
  relationship: string;
  widthEmu?: number;
  heightEmu?: number;
}

/** The first `pic:pic` inside raw `w:txbxContent`; the parser bridges its
 *  relationship to the surrounding `w:pict` media list as `{fileName}`. */
export function vmlTextboxPicture(value: unknown): VmlTextboxPicture | undefined {
  const content = textboxContentOf(value);
  if (!content) return undefined;
  const blip = firstTag(content, "blip");
  const extent = firstTag(content, "extent");
  const relationship = blip ? xmlAttribute(blip, "r:embed") : undefined;
  if (!relationship) return undefined;
  const width = extent ? xmlNumber(xmlAttribute(extent, "cx")) : undefined;
  const height = extent ? xmlNumber(xmlAttribute(extent, "cy")) : undefined;
  return {
    relationship,
    ...(width == null ? {} : { widthEmu: width }),
    ...(height == null ? {} : { heightEmu: height }),
  };
}

function textboxContentOf(value: unknown): string | undefined {
  if (!isRecord(value)) return undefined;
  const textbox = isRecord(value.textbox) ? value.textbox : undefined;
  if (typeof textbox?.txbxContent === "string") return textbox.txbxContent;
  for (const child of Object.values(value)) {
    const found = textboxContentOf(child);
    if (found) return found;
  }
  return undefined;
}

function firstTag(xml: string, localName: string): string | undefined {
  return new RegExp(`<(?:[-\\w]+:)?${localName}\\b[^>]*>`).exec(xml)?.[0];
}

function xmlAttribute(tag: string, name: string): string | undefined {
  return new RegExp(`(?:^|\\s)${name}\\s*=\\s*"([^"]*)"`).exec(tag)?.[1];
}

function xmlNumber(value: string | undefined): number | undefined {
  if (value == null) return undefined;
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : undefined;
}

function isRecord(value: unknown): value is Rec {
  return typeof value === "object" && value !== null;
}
