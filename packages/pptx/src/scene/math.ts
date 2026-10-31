import type { LayoutInline, LayoutMathPart, LayoutTextStyle } from "@docen/layout";
import { parse, type Element } from "@office-open/xml";

interface MathSegment {
  parts: LayoutMathPart[];
  widthPx: number;
  heightPx: number;
}

function textWidth(text: string, fontSizePx: number): number {
  return Math.max(fontSizePx * 0.45, text.length * fontSizePx * 0.52);
}

function child(element: Element, name: string): Element | undefined {
  return (element.elements ?? []).find((candidate) => candidate.name?.endsWith(`:${name}`));
}

function textOf(element: Element | undefined): string {
  if (!element) return "";
  if (element.text != null) return String(element.text).trim();
  return (element.elements ?? [])
    .map((candidate) =>
      candidate.type === "text" ? String(candidate.text ?? "") : textOf(candidate),
    )
    .join("")
    .trim();
}

function segment(element: Element, fontSizePx: number): MathSegment | undefined {
  if (element.name?.endsWith(":r") || element.name?.endsWith(":t")) {
    const text = textOf(element);
    if (!text) return undefined;
    return {
      parts: [{ text, xPx: 0, yPx: 0, fontSizePx }],
      widthPx: textWidth(text, fontSizePx),
      heightPx: fontSizePx,
    };
  }
  if (element.name?.endsWith(":f")) {
    const numerator = textOf(child(element, "num"));
    const denominator = textOf(child(element, "den"));
    const numeratorWidth = textWidth(numerator, fontSizePx);
    const denominatorWidth = textWidth(denominator, fontSizePx);
    const widthPx = Math.max(numeratorWidth, denominatorWidth) + 4;
    const heightPx = fontSizePx * 2 + 16;
    return {
      parts: [
        { text: numerator, xPx: (widthPx - numeratorWidth) / 2, yPx: 0, fontSizePx },
        {
          text: denominator,
          xPx: (widthPx - denominatorWidth) / 2,
          yPx: heightPx - fontSizePx,
          fontSizePx,
        },
      ],
      widthPx,
      heightPx,
    };
  }
  return undefined;
}

function mathRoot(element: Element): Element | undefined {
  if (element.name?.endsWith(":oMath")) return element;
  return (element.elements ?? []).map(mathRoot).find(Boolean);
}

function mathSegments(root: Element, fontSizePx: number): MathSegment[] {
  const segments: MathSegment[] = [];
  for (const element of root.elements ?? []) {
    if (element.name?.endsWith(":r")) {
      const next = segment(element, fontSizePx);
      const previous = segments.at(-1);
      if (next && previous && previous.heightPx === fontSizePx) {
        previous.parts.push({
          ...next.parts[0]!,
          xPx: previous.widthPx + 3,
        });
        previous.widthPx += next.widthPx + 3;
        continue;
      }
      if (next) segments.push(next);
      continue;
    }
    const fraction = segment(element, fontSizePx);
    if (fraction) segments.push(fraction);
  }
  return segments;
}

export function mathInline(
  content: string,
  style: LayoutTextStyle,
): Extract<LayoutInline, { kind: "math" }> {
  const fontSizePx = style.sizePx || 24;
  const source = mathRoot(parse(content));
  const segments = source ? mathSegments(source, fontSizePx) : [];
  const widthPx = segments.reduce((total, part) => total + part.widthPx + 3, 0);
  const heightPx = Math.max(fontSizePx, ...segments.map((part) => part.heightPx));
  const baseline = (heightPx - fontSizePx) / 2;
  let xPx = 0;
  const parts = segments.flatMap((part) => {
    const offset = xPx;
    xPx += part.widthPx + 3;
    return part.parts.map((item) => ({
      ...item,
      xPx: offset + item.xPx,
      yPx: part.heightPx === fontSizePx ? baseline + item.yPx : item.yPx,
    }));
  });
  return {
    kind: "math",
    label: parts.map((part) => part.text).join(" ") || "fx",
    widthPx: Math.max(fontSizePx, widthPx),
    heightPx,
    ...(parts.length > 0 ? { parts } : {}),
  };
}
