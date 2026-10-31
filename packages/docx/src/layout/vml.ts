// Legacy VML helpers shared by inline fallbacks and floating-group layout.

import { unescapeXml, type Rec } from "./guards";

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
