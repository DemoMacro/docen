import type { Styles, ColumnOptions, RowOptions, WorkbookOptions } from "@office-open/xlsx";

export function styledColumns(
  columns: readonly ColumnOptions[],
  first: number,
  last: number,
  update: (style?: number) => number,
): ColumnOptions[] {
  const result: ColumnOptions[] = [];
  let cursor = first;
  for (const column of [...columns].sort((left, right) => left.min - right.min)) {
    if (column.min > last && cursor <= last) {
      result.push({ min: cursor, max: last, style: update() });
      cursor = last + 1;
    }
    if (column.max < first || column.min > last) {
      result.push(column);
      continue;
    }
    if (column.min < first) result.push({ ...column, max: first - 1 });
    if (cursor < column.min) result.push({ min: cursor, max: column.min - 1, style: update() });
    const max = Math.min(column.max, last);
    result.push({ ...column, min: Math.max(column.min, first), max, style: update(column.style) });
    cursor = max + 1;
    if (column.max > last) result.push({ ...column, min: last + 1 });
  }
  if (cursor <= last) result.push({ min: cursor, max: last, style: update() });
  return result;
}

export function storeAxisStyles(workbook: WorkbookOptions, styles: Styles): void {
  const { fonts, fills, borders, cellXfs, customNumFmts } = styles.toDescriptorOptions();
  workbook.fonts = fonts;
  workbook.fills = fills;
  workbook.borders = borders;
  workbook.cellXfs = [...(workbook.cellXfs ?? []), ...cellXfs.slice(workbook.cellXfs?.length ?? 0)];
  if (customNumFmts.length) workbook.numFmts = [...customNumFmts];
}

export function styledRows(
  rows: readonly RowOptions[],
  first: number,
  last: number,
  update: (style: RowOptions["style"]) => number,
): RowOptions[] {
  const byNumber = new Map(rows.map((row, index) => [row.rowNumber ?? index + 1, row]));
  for (let number = first; number <= last; number++) {
    const row = byNumber.get(number) ?? { rowNumber: number };
    row.style = update(row.style);
    row.customFormat = true;
    row.customFormatDeclared = true;
    byNumber.set(number, row);
  }
  return [...byNumber]
    .sort(([left], [right]) => left - right)
    .map(([number, row], index) => {
      if (number !== index + 1) row.rowNumber ??= number;
      return row;
    });
}
