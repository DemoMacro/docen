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
  start: number;
  end: number;
  advances: number[];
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
  let offset = 0;
  let line = newLine(base.fontSize, offset);
  const finishLine = (): void => {
    lines.push(line);
    line = newLine(base.fontSize, offset);
  };

  for (const run of runs) {
    const style = styleOf(run, base, colorOf);
    for (const character of run.text) {
      if (character === "\n") {
        line.end = offset;
        finishLine();
        offset += character.length;
        line.start = offset;
        line.end = offset;
        continue;
      }
      let previous = line.segments.at(-1);
      let width =
        previous && sameStyle(previous, style)
          ? measure(previous.text + character, style) - previous.width
          : measure(character, style);
      if (wrap && line.width > 0 && line.width + width > maxWidth) {
        finishLine();
        previous = undefined;
        width = measure(character, style);
      }
      line.advances.push(width);
      offset += character.length;
      line.end = offset;
      if (previous && sameStyle(previous, style)) {
        previous.text += character;
        previous.width = measure(previous.text, style);
      } else {
        line.segments.push({ ...style, text: character, width });
      }
      line.width += width;
      line.height = Math.max(line.height, style.fontSize * 1.2);
    }
  }

  finishLine();
  return lines;
}

function newLine(fontSize: number, start: number): RichTextLine {
  return { segments: [], width: 0, height: fontSize * 1.2, start, end: start, advances: [] };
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
