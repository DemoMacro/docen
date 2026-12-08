import {
  columnToLetter,
  parseA1Cell,
  type RowOptions,
  type WorksheetOptions,
} from "@office-open/xlsx";

function orderCells(row: RowOptions, rowNumber: number): RowOptions {
  if (!row.cells || row.cells.length < 2) return row;
  const cells = row.cells.map((cell, index) => ({
    cell,
    column: (cell.reference && parseA1Cell(cell.reference)?.col) || index + 1,
  }));
  if (!cells.some(({ column }, index) => index > 0 && column < cells[index - 1]!.column))
    return row;
  cells.sort((left, right) => left.column - right.column);
  return {
    ...row,
    cells: cells.map(({ cell, column }, index) =>
      cell.reference === undefined && column !== index + 1
        ? { ...cell, reference: `${columnToLetter(column)}${rowNumber}` }
        : cell,
    ),
  };
}

export function orderWorksheetRows(sheet: WorksheetOptions): WorksheetOptions {
  if (!sheet.rows) return sheet;
  const rows = sheet.rows.map((row, index) => {
    const rowNumber = row.rowNumber ?? index + 1;
    return { row: orderCells(row, rowNumber), rowNumber };
  });
  if (rows.some(({ rowNumber }, index) => index > 0 && rowNumber < rows[index - 1]!.rowNumber))
    rows.sort((left, right) => left.rowNumber - right.rowNumber);
  if (rows.every(({ row }, index) => row === sheet.rows?.[index])) return sheet;
  return {
    ...sheet,
    rows: rows.map(({ row, rowNumber }, index) =>
      row.rowNumber === undefined && rowNumber !== index + 1 ? { ...row, rowNumber } : row,
    ),
  };
}
