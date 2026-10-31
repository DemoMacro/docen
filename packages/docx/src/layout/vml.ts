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

function isRecord(value: unknown): value is Rec {
  return typeof value === "object" && value !== null;
}
