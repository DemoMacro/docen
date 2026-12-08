import type { CellOptions, RichTextOptions } from "@office-open/xlsx";

import { formatCellValue } from "./number-format";

export type CellStyle = Exclude<NonNullable<CellOptions["style"]>, number>;
export const BORDER_SIDES = ["top", "bottom", "left", "right"] as const;
export type BorderSide = (typeof BORDER_SIDES)[number];

export function borderKey(
  style: CellStyle | undefined,
  side: BorderSide,
): BorderSide | "start" | "end" {
  const rtl = style?.alignment?.readingOrder === 2;
  if (side === "left" || side === "right") {
    const key = (side === "left") !== rtl ? "start" : "end";
    if (style?.border?.[key]) return key;
  }
  return side;
}

export function cellTextAlign(
  cell: CellOptions,
  style?: CellStyle,
  showFormula = false,
): "left" | "center" | "right" {
  const horizontal = style?.alignment?.horizontal;
  if (horizontal === "right" || horizontal === "center") return horizontal;
  if ((horizontal && horizontal !== "general") || (showFormula && cell.formula)) return "left";
  if (cell.error || typeof cell.value === "boolean") return "center";
  return typeof cell.value === "number" || cell.value instanceof Date ? "right" : "left";
}
export type CellColor = NonNullable<NonNullable<CellStyle["font"]>["color"]>;

export function fillColorOf(
  style: CellStyle | undefined,
  colorOf: (color: CellColor | undefined, fallback: string) => string,
  hasBackgroundImage = false,
): string {
  const fill = style?.fill;
  if (fill?.type === "solid" || fill?.patternType === "solid")
    return colorOf(fill.foregroundColor, "#ffffff");
  return hasBackgroundImage ? "transparent" : "#ffffff";
}

export function richTextOf(cell: CellOptions): RichTextOptions | undefined {
  if (typeof cell.value !== "object" || cell.value === null || cell.value instanceof Date)
    return undefined;
  return "runs" in cell.value ? cell.value : undefined;
}

export function cellEntry(cell: CellOptions, date1904: boolean): string {
  if (typeof cell.formula === "string") return `=${cell.formula}`;
  if (cell.formula && typeof cell.formula === "object") return `=${cell.formula.formula}`;
  return displayCell(cell, undefined, date1904);
}

export function displayCell(
  cell: CellOptions,
  style: CellStyle | undefined,
  date1904: boolean,
): string {
  if (cell.error !== undefined) return cell.error;
  const value = cell.value;
  if (value === null || value === undefined) return "";
  if (value instanceof Date || typeof value === "number" || typeof value === "boolean")
    return formatCellValue(value, style?.numFmt, date1904);
  if (typeof value === "object")
    return value.text ?? value.runs?.map((run) => run.text).join("") ?? "";
  return String(value);
}
