import type { RichTextRunOptions } from "@office-open/xlsx";

export interface RichTextStyle {
  fontSize: number;
  fontFamily?: string;
  fontWeight: "bold" | "normal";
  fontStyle: "italic" | "normal";
  fill: string;
  textDecoration?: "under" | "delete" | "under-delete";
  verticalAlign?: "superscript" | "subscript";
}

export interface RichTextSegment extends RichTextStyle {
  text: string;
  width: number;
}

export interface RichTextLine {
  segments: RichTextSegment[];
  width: number;
  height: number;
}

export function richTextLinesOf(
  runs: RichTextRunOptions[],
  base: RichTextStyle,
  maxWidth: number,
  wrap: boolean,
  colorOf: (
    color: NonNullable<RichTextRunOptions["properties"]>["color"],
    fallback: string,
  ) => string,
  measure: (text: string, style: RichTextStyle) => number,
): RichTextLine[] {
  const lines: RichTextLine[] = [];
  let line = newLine(base.fontSize);
  const finishLine = (): void => {
    lines.push(line);
    line = newLine(base.fontSize);
  };

  for (const run of runs) {
    const style = styleOf(run, base, colorOf);
    for (const character of run.text) {
      if (character === "\n") {
        finishLine();
        continue;
      }
      const width = measure(character, style);
      if (wrap && line.width > 0 && line.width + width > maxWidth) finishLine();
      const previous = line.segments.at(-1);
      if (previous && sameStyle(previous, style)) {
        previous.text += character;
        previous.width += width;
      } else {
        line.segments.push({ ...style, text: character, width });
      }
      line.width += width;
      line.height = Math.max(line.height, style.fontSize * 1.2);
    }
  }

  if (line.segments.length || lines.length === 0) finishLine();
  return lines;
}

function newLine(fontSize: number): RichTextLine {
  return { segments: [], width: 0, height: fontSize * 1.2 };
}

function styleOf(
  run: RichTextRunOptions,
  base: RichTextStyle,
  colorOf: (
    color: NonNullable<RichTextRunOptions["properties"]>["color"],
    fallback: string,
  ) => string,
): RichTextStyle {
  const properties = run.properties;
  const underline =
    properties?.underline === undefined
      ? base.textDecoration === "under" || base.textDecoration === "under-delete"
      : properties.underline !== "none";
  const strike =
    properties?.strike ??
    (base.textDecoration === "delete" || base.textDecoration === "under-delete");
  const verticalAlign = properties?.vertAlign ?? base.verticalAlign;
  const textDecoration = underline
    ? strike
      ? "under-delete"
      : "under"
    : strike
      ? "delete"
      : undefined;
  return {
    fontSize: properties?.size === undefined ? base.fontSize : (properties.size * 4) / 3,
    fontFamily: properties?.font ?? base.fontFamily,
    fontWeight:
      properties?.bold === undefined ? base.fontWeight : properties.bold ? "bold" : "normal",
    fontStyle:
      properties?.italic === undefined ? base.fontStyle : properties.italic ? "italic" : "normal",
    fill: properties?.color ? colorOf(properties.color, base.fill) : base.fill,
    ...(textDecoration ? { textDecoration } : {}),
    ...(verticalAlign === "superscript" || verticalAlign === "subscript" ? { verticalAlign } : {}),
  };
}

function sameStyle(left: RichTextStyle, right: RichTextStyle): boolean {
  return (
    left.fontSize === right.fontSize &&
    left.fontFamily === right.fontFamily &&
    left.fontWeight === right.fontWeight &&
    left.fontStyle === right.fontStyle &&
    left.fill === right.fill &&
    left.textDecoration === right.textDecoration &&
    left.verticalAlign === right.verticalAlign
  );
}
