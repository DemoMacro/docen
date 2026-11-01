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
