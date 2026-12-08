import { parseA1Cell, type SelectionOptions, type WorksheetOptions } from "@office-open/xlsx";

import { frozenPaneOf, SHEET_BOUNDS } from "./axis";
import { containsCell, parseCellRange, type CellRange } from "./range";

interface CellAddress {
  row: number;
  column: number;
}

export interface SheetSelection {
  selected: CellAddress;
  end: CellAddress;
  override: CellRange | null;
  additional: CellRange[];
}

function parseSelectionRange(reference: string): CellRange | undefined {
  const range = parseCellRange(reference);
  if (
    !range ||
    range.startRow < 1 ||
    range.endRow > SHEET_BOUNDS.rows ||
    range.endColumn > SHEET_BOUNDS.columns
  )
    return;
  return range;
}

export function readSheetSelection(sheet: WorksheetOptions): SheetSelection | undefined {
  const pane = sheet.freezePanes?.activePane ?? "topLeft";
  const selection = sheet.selection?.find((entry) => (entry.pane ?? "topLeft") === pane);
  if (!selection) return;

  const parsed = selection.activeCell ? parseA1Cell(selection.activeCell) : undefined;
  const active =
    parsed &&
    parsed.row >= 1 &&
    parsed.row <= SHEET_BOUNDS.rows &&
    parsed.col <= SHEET_BOUNDS.columns
      ? { row: parsed.row, column: parsed.col }
      : undefined;
  const ranges = (selection.sqref?.trim().split(/\s+/) ?? []).map(parseSelectionRange);
  const hinted = ranges[selection.activeCellId ?? 0];
  const primary =
    active && !containsCell(hinted, active.row, active.column)
      ? (ranges.find((range) => containsCell(range, active.row, active.column)) ?? hinted)
      : hinted;
  const range = primary ?? ranges.find((entry) => entry !== undefined);
  const selected =
    range && (!active || !containsCell(range, active.row, active.column))
      ? { row: range.startRow, column: range.startColumn }
      : active;
  if (!selected) return;

  const areaIndex = ranges.indexOf(range);
  return {
    selected,
    end: range
      ? {
          row: selected.row === range.endRow ? range.startRow : range.endRow,
          column: selected.column === range.endColumn ? range.startColumn : range.endColumn,
        }
      : { ...selected },
    override: range ?? null,
    additional: ranges
      .slice(areaIndex + 1)
      .concat(ranges.slice(0, areaIndex))
      .filter((entry): entry is CellRange => entry !== undefined),
  };
}

function paneAtCell(sheet: WorksheetOptions, cell: CellAddress): SelectionOptions["pane"] {
  const frozen = frozenPaneOf(sheet, SHEET_BOUNDS);
  if (!frozen.rows && !frozen.columns) return sheet.freezePanes?.activePane;
  if (frozen.rows && cell.row > frozen.rows) {
    if (frozen.columns && cell.column > frozen.columns) return "bottomRight";
    return "bottomLeft";
  }
  if (frozen.columns && cell.column > frozen.columns) return "topRight";
  return "topLeft";
}

export function writeSheetSelection(
  sheet: WorksheetOptions,
  cell: CellAddress,
  activeCell: string,
  sqref: string,
): WorksheetOptions {
  const pane = paneAtCell(sheet, cell);
  const selections = [...(sheet.selection ?? [])];
  const index = selections.findIndex((entry) => (entry.pane ?? "topLeft") === (pane ?? "topLeft"));
  const selection = { ...(pane ? { pane } : {}), activeCell, sqref };
  if (index < 0) selections.push(selection);
  else selections[index] = selection;
  return {
    ...sheet,
    selection: selections,
    ...(sheet.freezePanes && pane
      ? { freezePanes: { ...sheet.freezePanes, activePane: pane, activePanePresent: true } }
      : {}),
    ...(sheet.sheetViewsPresent === false ? { sheetViewsPresent: true } : {}),
  };
}
