import { parseA1Cell } from "@office-open/xlsx";

export interface CellRange {
  startRow: number;
  endRow: number;
  startColumn: number;
  endColumn: number;
}

export function containsCell(range: CellRange | undefined, row: number, column: number): boolean {
  return (
    range !== undefined &&
    row >= range.startRow &&
    row <= range.endRow &&
    column >= range.startColumn &&
    column <= range.endColumn
  );
}

export function subtractRange(range: CellRange, removed: CellRange): CellRange[] {
  const startRow = Math.max(range.startRow, removed.startRow);
  const endRow = Math.min(range.endRow, removed.endRow);
  const startColumn = Math.max(range.startColumn, removed.startColumn);
  const endColumn = Math.min(range.endColumn, removed.endColumn);
  if (startRow > endRow || startColumn > endColumn) return [range];

  const remaining: CellRange[] = [];
  if (range.startRow < startRow) remaining.push({ ...range, endRow: startRow - 1 });
  if (range.startColumn < startColumn)
    remaining.push({ ...range, startRow, endRow, endColumn: startColumn - 1 });
  if (endColumn < range.endColumn)
    remaining.push({ ...range, startRow, endRow, startColumn: endColumn + 1 });
  if (endRow < range.endRow) remaining.push({ ...range, startRow: endRow + 1 });
  return remaining;
}

export function parseCellRange(value: string): CellRange | undefined {
  const parts = value.split(":");
  const start = parseA1Cell(parts[0] ?? "");
  const end = parseA1Cell(parts[1] ?? parts[0] ?? "");
  if (!start || !end) return undefined;
  return {
    startRow: Math.min(start.row, end.row),
    endRow: Math.max(start.row, end.row),
    startColumn: Math.min(start.col, end.col),
    endColumn: Math.max(start.col, end.col),
  };
}
