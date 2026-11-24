import type { ChartExSpaceOptions, ChartExText, ChartSpaceOptions } from "@office-open/core/chart";
import {
  formatReferenceArea,
  parseFormula,
  stringifyFormula,
  traverseFormula,
  type FormulaRangeEdge,
} from "@office-open/formula";
import { columnToLetter, parseA1Cell } from "@office-open/xlsx";
import type { WorkbookOptions, WorksheetOptions } from "@office-open/xlsx";

export type WorksheetAxis = "row" | "column";

export interface StructureChange {
  axis: WorksheetAxis;
  at: number;
  count: number;
  operation: "insert" | "delete";
}

const AXIS_LIMIT = { row: 1_048_576, column: 16_384 } as const;

function referenceOf(row: number, column: number): string {
  return columnToLetter(column) + row;
}

function parseCellAddress(reference: string):
  | {
      col: number;
      row: number;
      columnAbsolute: boolean;
      rowAbsolute: boolean;
    }
  | undefined {
  const match = reference.match(/^(\$?)([A-Za-z]+)(\$?)(\d+)$/u);
  const parsed = match ? parseA1Cell(match[2]!.toUpperCase() + match[4]) : undefined;
  if (!match || !parsed) return undefined;
  return {
    col: parsed.col,
    row: parsed.row,
    columnAbsolute: match[1] === "$",
    rowAbsolute: match[3] === "$",
  };
}

function formatCellAddress(
  row: number,
  column: number,
  source: { columnAbsolute: boolean; rowAbsolute: boolean },
): string {
  const columnMarker = source.columnAbsolute ? "$" : "";
  const rowMarker = source.rowAbsolute ? "$" : "";
  return `${columnMarker}${columnToLetter(column)}${rowMarker}${row}`;
}

function transformSheetLocation(
  location: string,
  change: StructureChange,
  sheetName: string,
): string {
  const match = location.match(/^(?:('(?:[^']|'')+'|[^!]+)!)?(.+)$/u);
  if (!match) return location;
  const sourceSheet = match[1]?.replace(/^'|'$/gu, "").replace(/''/gu, "'") ?? sheetName;
  if (sourceSheet.toLocaleLowerCase() !== sheetName.toLocaleLowerCase()) return location;
  return transformFormulaReferences("=" + match[2], change, sheetName, sheetName).slice(1);
}

function coordinateOf(edge: FormulaRangeEdge, axis: WorksheetAxis): number | undefined {
  if ("kind" in edge) {
    if (axis === "row" && edge.kind === "whole-row") return edge.row;
    if (axis === "column" && edge.kind === "whole-column") return edge.column;
    return undefined;
  }
  return axis === "row" ? edge.row : edge.column;
}

function withCoordinate(
  edge: FormulaRangeEdge,
  axis: WorksheetAxis,
  coordinate: number,
): FormulaRangeEdge {
  if ("kind" in edge)
    return edge.kind === "whole-row"
      ? { ...edge, row: coordinate }
      : { ...edge, column: coordinate };
  return axis === "row" ? { ...edge, row: coordinate } : { ...edge, column: coordinate };
}

export function transformAddressRange(
  start: number,
  end: number,
  change: StructureChange,
): [number, number] | undefined {
  const { at, count, operation } = change;
  if (operation === "insert") {
    if (at <= start) {
      if (end + count > AXIS_LIMIT[change.axis])
        throw new Error("The edit would move cells beyond the worksheet limit.");
      return [start + count, end + count];
    }
    if (at <= end) {
      if (end + count > AXIS_LIMIT[change.axis])
        throw new Error("The edit would extend a range beyond the worksheet limit.");
      return [start, end + count];
    }
    return [start, end];
  }

  const deletedEnd = at + count - 1;
  if (end < at) return [start, end];
  if (start > deletedEnd) return [start - count, end - count];
  const nextStart = start < at ? start : at;
  const nextEnd = end > deletedEnd ? end - count : at - 1;
  return nextStart <= nextEnd ? [nextStart, nextEnd] : undefined;
}

export function transformAddress(index: number, change: StructureChange): number | undefined {
  return transformAddressRange(index, index, change)?.[0];
}

export function transformCellReference(
  reference: string,
  change: StructureChange,
): string | undefined {
  const position = parseCellAddress(reference);
  if (!position) return reference;
  const index = change.axis === "row" ? position.row : position.col;
  const mapped = transformAddress(index, change);
  if (mapped === undefined) return undefined;
  return formatCellAddress(
    change.axis === "row" ? mapped : position.row,
    change.axis === "column" ? mapped : position.col,
    position,
  );
}

function transformPaneBoundary(boundary: number, change: StructureChange): number {
  if (boundary <= 0) return boundary;
  if (change.operation === "insert")
    return change.at <= boundary ? boundary + change.count : boundary;

  const deletedEnd = change.at + change.count - 1;
  if (deletedEnd < boundary) return boundary - change.count;
  if (change.at > boundary) return boundary;
  return Math.max(0, change.at - 1);
}

type PageBreak = NonNullable<WorksheetOptions["rowBreaks"]>[number];

function transformPageBreaks(
  breaks: PageBreak[] | undefined,
  axis: WorksheetAxis,
  change: StructureChange,
): PageBreak[] | undefined {
  const fullExtent = axis === "row" ? AXIS_LIMIT.column - 1 : AXIS_LIMIT.row - 1;
  return breaks?.flatMap((pageBreak) => {
    if (change.axis === axis) {
      const mappedId = transformAddress(pageBreak.id + 1, change);
      return mappedId === undefined ? [] : [{ ...pageBreak, id: mappedId - 1 }];
    }

    if (pageBreak.max === fullExtent) {
      if (!pageBreak.min) return [pageBreak];
      const mappedMin = transformAddress(pageBreak.min + 1, change);
      return [
        {
          ...pageBreak,
          min: mappedMin === undefined ? change.at - 1 : mappedMin - 1,
        },
      ];
    }

    const extent = transformAddressRange(
      (pageBreak.min ?? 0) + 1,
      (pageBreak.max ?? 0) + 1,
      change,
    );
    if (!extent) return [];
    return [
      {
        ...pageBreak,
        ...(pageBreak.min !== undefined || extent[0] > 1 ? { min: extent[0] - 1 } : {}),
        ...(pageBreak.max !== undefined || extent[1] > 1 ? { max: extent[1] - 1 } : {}),
      },
    ];
  });
}

export function transformRangeReference(
  reference: string,
  change: StructureChange,
): string | undefined {
  const [first, last = first] = reference.split(":");
  const start = first ? parseCellAddress(first) : undefined;
  const end = last ? parseCellAddress(last) : undefined;
  if (!start || !end) return reference;
  const mapped = transformAddressRange(
    change.axis === "row" ? start.row : start.col,
    change.axis === "row" ? end.row : end.col,
    change,
  );
  if (!mapped) return undefined;
  const from = formatCellAddress(
    change.axis === "row" ? mapped[0] : start.row,
    change.axis === "column" ? mapped[0] : start.col,
    start,
  );
  const to = formatCellAddress(
    change.axis === "row" ? mapped[1] : end.row,
    change.axis === "column" ? mapped[1] : end.col,
    end,
  );
  return from === to ? from : `${from}:${to}`;
}

export function transformFormulaReferences(
  formula: string,
  change: StructureChange,
  formulaSheet: string,
  changedSheet: string,
): string {
  const ast = parseFormula(formula);
  traverseFormula(ast, (node) => {
    if (node.kind !== "reference" || !node.reference?.areas?.length) return;
    const areas = node.reference.areas.flatMap((area) => {
      if (area.workbook || (area.fromSheet && area.toSheet && area.fromSheet !== area.toSheet))
        return [area];
      const referencedSheet = area.fromSheet ?? formulaSheet;
      if (referencedSheet.toLocaleLowerCase() !== changedSheet.toLocaleLowerCase()) return [area];
      const start = coordinateOf(area.start, change.axis);
      const end = area.end ? coordinateOf(area.end, change.axis) : start;
      if (start === undefined || end === undefined) return [area];
      const mapped = transformAddressRange(start, end, change);
      if (!mapped) return [];
      return [
        {
          ...area,
          start: withCoordinate(area.start, change.axis, mapped[0]),
          ...(area.end ? { end: withCoordinate(area.end, change.axis, mapped[1]) } : {}),
        },
      ];
    });
    if (areas.length === 0) {
      delete node.reference;
      node.raw = "#REF!";
      return;
    }
    node.reference = { ...node.reference, areas };
    node.raw = `${areas
      .map((area) => formatReferenceArea(area, node.dialect ?? ast.dialect ?? "excel"))
      .join(",")}${node.reference.spill ? "#" : ""}`;
  });
  return stringifyFormula(ast);
}

export function transformWorkbookReferences(
  workbook: WorkbookOptions,
  changedSheet: WorksheetOptions,
  change: StructureChange,
): void {
  const changedSheetName = changedSheet.name ?? "Sheet1";
  if (
    workbook.worksheets?.some((sheet) =>
      sheet.rows?.some((row) =>
        row.cells?.some(
          (cell) =>
            typeof cell.formula === "object" &&
            (cell.formula.type === "shared" || cell.formula.type === "dataTable"),
        ),
      ),
    )
  )
    throw new Error(
      "This workbook contains shared or data-table formulas that cannot be changed safely.",
    );
  for (const sheet of workbook.worksheets ?? []) {
    const formulaSheet = sheet.name ?? "Sheet1";
    for (const chart of sheet.charts ?? [])
      transformChartReferences(chart, change, formulaSheet, changedSheetName);
    for (const chart of sheet.chartExs ?? [])
      transformChartExReferences(chart, change, formulaSheet, changedSheetName);
    for (const row of sheet.rows ?? [])
      for (const cell of row.cells ?? [])
        if (cell.formula) {
          const formula = typeof cell.formula === "string" ? cell.formula : cell.formula.formula;
          const next = transformFormulaReferences(formula, change, formulaSheet, changedSheetName);
          if (typeof cell.formula === "string") cell.formula = next;
          else {
            cell.formula = {
              ...cell.formula,
              formula: next,
              ...(cell.formula.reference
                ? { reference: transformRangeReference(cell.formula.reference, change) }
                : {}),
              ...(cell.formula.inputCell1
                ? { inputCell1: transformCellReference(cell.formula.inputCell1, change) }
                : {}),
              ...(cell.formula.inputCell2
                ? { inputCell2: transformCellReference(cell.formula.inputCell2, change) }
                : {}),
            };
          }
        }
  }
  for (const name of workbook.definedNames ?? []) {
    const localSheet =
      name.localSheetId === undefined ? undefined : workbook.worksheets?.[name.localSheetId];
    if (name.localSheetId !== undefined && localSheet !== changedSheet) continue;
    name.value = transformFormulaReferences(
      name.value,
      change,
      localSheet?.name ?? changedSheetName,
      changedSheetName,
    );
  }
}

function transformChartFormula(
  formula: string | undefined,
  change: StructureChange,
  formulaSheet: string,
  changedSheet: string,
): string | undefined {
  return formula === undefined
    ? undefined
    : transformFormulaReferences(formula, change, formulaSheet, changedSheet);
}

function transformChartReferences(
  chart: ChartSpaceOptions,
  change: StructureChange,
  formulaSheet: string,
  changedSheet: string,
): void {
  chart.categoryFormula = transformChartFormula(
    chart.categoryFormula,
    change,
    formulaSheet,
    changedSheet,
  );
  if (typeof chart.title === "object" && chart.title !== null && "referenceFormula" in chart.title)
    chart.title.referenceFormula = transformChartFormula(
      chart.title.referenceFormula,
      change,
      formulaSheet,
      changedSheet,
    );
  for (const series of chart.series) {
    series.nameFormula = transformChartFormula(
      series.nameFormula,
      change,
      formulaSheet,
      changedSheet,
    );
    series.valueFormula = transformChartFormula(
      series.valueFormula,
      change,
      formulaSheet,
      changedSheet,
    );
    if ("xFormula" in series)
      series.xFormula = transformChartFormula(series.xFormula, change, formulaSheet, changedSheet);
    if ("bubbleSizeFormula" in series)
      series.bubbleSizeFormula = transformChartFormula(
        series.bubbleSizeFormula,
        change,
        formulaSheet,
        changedSheet,
      );
    if (series.categorySource)
      series.categorySource.categoryFormula = transformChartFormula(
        series.categorySource.categoryFormula,
        change,
        formulaSheet,
        changedSheet,
      );
    for (const errorBar of series.errorBars ?? []) {
      errorBar.plusFormula = transformChartFormula(
        errorBar.plusFormula,
        change,
        formulaSheet,
        changedSheet,
      );
      errorBar.minusFormula = transformChartFormula(
        errorBar.minusFormula,
        change,
        formulaSheet,
        changedSheet,
      );
    }
  }
  for (const group of chart.secondaryGroups ?? [])
    for (const series of group.series) {
      series.nameFormula = transformChartFormula(
        series.nameFormula,
        change,
        formulaSheet,
        changedSheet,
      );
      series.valueFormula = transformChartFormula(
        series.valueFormula,
        change,
        formulaSheet,
        changedSheet,
      );
      if (series.categorySource)
        series.categorySource.categoryFormula = transformChartFormula(
          series.categorySource.categoryFormula,
          change,
          formulaSheet,
          changedSheet,
        );
    }
}

function transformChartExText(
  text: ChartExText | undefined,
  change: StructureChange,
  formulaSheet: string,
  changedSheet: string,
): void {
  if (text && "formula" in text && text.formula)
    text.formula.text = transformFormulaReferences(
      text.formula.text,
      change,
      formulaSheet,
      changedSheet,
    );
}

function transformChartExReferences(
  chart: ChartExSpaceOptions,
  change: StructureChange,
  formulaSheet: string,
  changedSheet: string,
): void {
  for (const data of [chart.chartData, chart.chartDataIntentionallyChanged])
    for (const entry of data?.data ?? [])
      for (const dimension of entry.dimensions)
        for (const formula of [dimension.formula, dimension.normalizedFormula])
          if (formula)
            formula.text = transformFormulaReferences(
              formula.text,
              change,
              formulaSheet,
              changedSheet,
            );
  transformChartExText(chart.chart?.title?.text, change, formulaSheet, changedSheet);
  for (const axis of chart.chart?.plotArea.axes ?? []) {
    transformChartExText(axis.title?.text, change, formulaSheet, changedSheet);
    transformChartExText(axis.units?.label?.text, change, formulaSheet, changedSheet);
  }
}

export function transformWorksheetOptions(sheet: WorksheetOptions, change: StructureChange): void {
  const transformRefs = <T extends { ref: string }>(items: T[] | undefined): T[] | undefined =>
    items?.flatMap((item) => {
      const ref = transformRangeReference(item.ref, change);
      return ref ? [{ ...item, ref }] : [];
    });
  if (
    sheet.pivotTables?.length ||
    sheet.queryTables?.length ||
    sheet.singleXmlCells?.length ||
    sheet.dataConsolidate?.refs?.length ||
    sheet.webPublishItems?.some((item) => item.sourceRef) ||
    sheet.controls?.length ||
    sheet.oleObjects?.length
  )
    throw new Error("This worksheet contains range-based features that cannot be changed safely.");
  if (sheet.pivotSelection)
    throw new Error("This worksheet contains reference metadata that cannot be changed safely.");
  if (
    sheet.tables?.some(
      (table) =>
        table.tableType === "xml" ||
        table.columns.some(
          (column) => column.mapping || column.calculatedColumnFormula || column.totalsRowFormula,
        ),
    )
  )
    throw new Error(
      "This worksheet contains mapped or formula-driven tables that cannot be changed safely.",
    );
  if (
    sheet.rows?.some((row) =>
      row.cells?.some(
        (cell) =>
          typeof cell.formula === "object" &&
          (cell.formula.type === "shared" || cell.formula.type === "dataTable"),
      ),
    )
  )
    throw new Error(
      "This worksheet contains shared or data-table formulas that cannot be changed safely.",
    );
  if ((sheet.comments?.length ?? 0) > 0 && sheet.commentsVmlSource)
    throw new Error(
      "This worksheet contains source VML comments that cannot be repositioned safely.",
    );
  if (sheet.charts?.length || sheet.chartExs?.length)
    throw new Error("This worksheet contains chart data references that cannot be changed safely.");

  const transformAnchors = (
    items:
      | Array<{
          row: number;
          col: number;
          toRow?: number;
          toCol?: number;
          anchorType?: string;
          editAs?: string;
        }>
      | undefined,
  ): void => {
    for (const item of items ?? []) {
      if ((item.anchorType ?? item.editAs) === "absolute") continue;
      const mapAnchor = (coordinate: number): number =>
        Math.max(1, transformAddress(coordinate, change) ?? change.at - 1);
      const start = change.axis === "row" ? item.row : item.col;
      const mappedStart = mapAnchor(start);
      if (change.axis === "row") item.row = mappedStart;
      else item.col = mappedStart;
      if (item.toRow !== undefined && item.toCol !== undefined) {
        const end = change.axis === "row" ? item.toRow : item.toCol;
        const mappedEnd = mapAnchor(end);
        if (change.axis === "row") item.toRow = mappedEnd;
        else item.toCol = mappedEnd;
      }
    }
  };
  transformAnchors(sheet.images);
  transformAnchors(sheet.smartArts);
  transformAnchors(sheet.shapes);
  transformAnchors(sheet.connectors);
  transformAnchors(sheet.groups);
  transformAnchors(sheet.contentParts);

  const transformSortState = <T extends { ref: string; conditions?: Array<{ ref: string }> }>(
    sortState: T | undefined,
  ): T | undefined => {
    if (!sortState) return undefined;
    const ref = transformRangeReference(sortState.ref, change);
    if (!ref) return undefined;
    return {
      ...sortState,
      ref,
      ...(sortState.conditions
        ? {
            conditions: sortState.conditions.flatMap((condition) => {
              const ref = transformRangeReference(condition.ref, change);
              return ref ? [{ ...condition, ref }] : [];
            }),
          }
        : {}),
    };
  };

  const transformReference = (reference: string): string | undefined =>
    transformRangeReference(reference, change);
  const transformSqref = (sqref: string): string | undefined => {
    const ranges = sqref
      .trim()
      .split(/\s+/u)
      .flatMap((reference) => transformReference(reference) ?? []);
    return ranges.length ? ranges.join(" ") : undefined;
  };

  const rows: NonNullable<WorksheetOptions["rows"]> = [];
  for (const [index, row] of (sheet.rows ?? []).entries()) {
    const rowNumber = row.rowNumber ?? index + 1;
    const nextRow = change.axis === "row" ? transformAddress(rowNumber, change) : rowNumber;
    if (nextRow === undefined) continue;
    row.rowNumber = nextRow;
    delete row.spans;
    const cells: NonNullable<typeof row.cells> = [];
    for (const [cellIndex, cell] of (row.cells ?? []).entries()) {
      const position = parseA1Cell(cell.reference ?? referenceOf(rowNumber, cellIndex + 1));
      if (!position) {
        cells.push(cell);
        continue;
      }
      const index = change.axis === "row" ? position.row : position.col;
      const mapped = transformAddress(index, change);
      if (mapped === undefined) continue;
      cell.reference = referenceOf(
        change.axis === "row" ? mapped : position.row,
        change.axis === "column" ? mapped : position.col,
      );
      cells.push(cell);
    }
    row.cells = cells;
    rows.push(row);
  }
  sheet.rows = rows;
  sheet.rows.sort((left, right) => (left.rowNumber ?? 1) - (right.rowNumber ?? 1));
  if (rows.length === 0) delete sheet.rows;

  if (change.axis === "column")
    sheet.columns = (sheet.columns ?? []).flatMap((column) => {
      const range = transformAddressRange(column.min, column.max, change);
      return range ? [{ ...column, min: range[0], max: range[1] }] : [];
    });

  sheet.mergeCells = transformRefs(sheet.mergeCells);
  sheet.protectedRanges = sheet.protectedRanges?.flatMap((range) => {
    const sqref = transformSqref(range.sqref);
    return sqref ? [{ ...range, sqref }] : [];
  });
  if (sheet.scenarios) {
    const sqref = sheet.scenarios.sqref ? transformSqref(sheet.scenarios.sqref) : undefined;
    sheet.scenarios = {
      ...sheet.scenarios,
      ...(sheet.scenarios.sqref ? { sqref } : {}),
      scenarios: sheet.scenarios.scenarios.map((scenario) => ({
        ...scenario,
        inputCells: scenario.inputCells.flatMap((inputCell) => {
          const reference = transformCellReference(inputCell.reference, change);
          return reference ? [{ ...inputCell, reference }] : [];
        }),
      })),
    };
  }
  sheet.smartTags = sheet.smartTags?.flatMap((item) => {
    const reference = transformSqref(item.reference);
    return reference ? [{ ...item, reference }] : [];
  });
  sheet.conditionalFormats = sheet.conditionalFormats?.flatMap((item) => {
    const sqref = transformSqref(item.sqref);
    return sqref
      ? [
          {
            ...item,
            sqref,
            rules: item.rules.map((rule) => ({
              ...rule,
              ...(rule.formulas
                ? {
                    formulas: rule.formulas.map((formula) =>
                      transformFormulaReferences(
                        formula,
                        change,
                        sheet.name ?? "Sheet1",
                        sheet.name ?? "Sheet1",
                      ),
                    ),
                  }
                : {}),
            })),
          },
        ]
      : [];
  });
  sheet.dataValidations = sheet.dataValidations?.flatMap((item) => {
    const sqref = transformSqref(item.sqref);
    return sqref
      ? [
          {
            ...item,
            sqref,
            ...(item.formula1
              ? {
                  formula1: transformFormulaReferences(
                    item.formula1,
                    change,
                    sheet.name ?? "Sheet1",
                    sheet.name ?? "Sheet1",
                  ),
                }
              : {}),
            ...(item.formula2
              ? {
                  formula2: transformFormulaReferences(
                    item.formula2,
                    change,
                    sheet.name ?? "Sheet1",
                    sheet.name ?? "Sheet1",
                  ),
                }
              : {}),
          },
        ]
      : [];
  });
  sheet.ignoredErrors = sheet.ignoredErrors?.flatMap((item) => {
    const sqref = transformSqref(item.sqref);
    return sqref ? [{ ...item, sqref }] : [];
  });
  if (sheet.autoFilter) {
    const source = typeof sheet.autoFilter === "string" ? sheet.autoFilter : sheet.autoFilter.ref;
    const ref = transformRangeReference(source, change);
    if (ref) {
      const originalFilterStart = parseCellAddress(source.split(":")[0] ?? "")?.col;
      const originalFilterEnd = parseCellAddress(
        source.split(":")[1] ?? source.split(":")[0] ?? "",
      )?.col;
      const changesFilterColumns =
        change.axis === "column" &&
        originalFilterStart !== undefined &&
        originalFilterEnd !== undefined &&
        change.at <= originalFilterEnd &&
        (change.at > originalFilterStart ||
          (change.operation === "delete" && change.at === originalFilterStart));
      sheet.autoFilter =
        typeof sheet.autoFilter === "string"
          ? ref
          : {
              ...sheet.autoFilter,
              ref,
              ...(sheet.autoFilter.sortState
                ? { sortState: transformSortState(sheet.autoFilter.sortState) }
                : {}),
            };
      if (typeof sheet.autoFilter !== "string" && sheet.autoFilter.columns) {
        const relativeIndex = (originalFilterStart ?? 1) - 1;
        const changedIndex = change.at - 1 - relativeIndex;
        sheet.autoFilter.columns = sheet.autoFilter.columns.flatMap((filter) => {
          if (!changesFilterColumns) return [filter];
          if (
            change.operation === "delete" &&
            filter.colId >= changedIndex &&
            filter.colId < changedIndex + change.count
          )
            return [];
          return [
            {
              ...filter,
              colId:
                change.operation === "insert" && filter.colId >= changedIndex
                  ? filter.colId + change.count
                  : change.operation === "delete" && filter.colId >= changedIndex + change.count
                    ? filter.colId - change.count
                    : filter.colId,
            },
          ];
        });
      }
    } else delete sheet.autoFilter;
  }
  sheet.tables = sheet.tables?.flatMap((table) => {
    const ref = transformRangeReference(table.ref, change);
    if (!ref) return [];
    const autoFilter =
      typeof table.autoFilter === "string"
        ? transformRangeReference(table.autoFilter, change)
        : table.autoFilter
          ? {
              ...table.autoFilter,
              ref: transformRangeReference(table.autoFilter.ref, change) ?? table.autoFilter.ref,
              ...(table.autoFilter.sortState
                ? { sortState: transformSortState(table.autoFilter.sortState) }
                : {}),
            }
          : undefined;
    const sortState = transformSortState(table.sortState);
    return [
      {
        ...table,
        ref,
        ...(autoFilter ? { autoFilter } : {}),
        ...(sortState ? { sortState } : {}),
      },
    ];
  });
  if (typeof sheet.sortState !== "undefined") {
    const sortState = transformSortState(sheet.sortState);
    if (sortState) sheet.sortState = sortState;
    else delete sheet.sortState;
  }
  if (sheet.properties?.syncRef) {
    const syncRef = transformReference(sheet.properties.syncRef);
    sheet.properties = { ...sheet.properties, syncRef };
  }
  sheet.hyperlinks = sheet.hyperlinks?.flatMap((item) => {
    const cell = transformCellReference(item.cell, change);
    return cell
      ? [
          {
            ...item,
            cell,
            ...(item.location
              ? { location: transformSheetLocation(item.location, change, sheet.name ?? "Sheet1") }
              : {}),
          },
        ]
      : [];
  });
  sheet.comments = sheet.comments?.flatMap((item) => {
    const cell = transformCellReference(item.cell, change);
    return cell ? [{ ...item, cell }] : [];
  });
  for (const comment of sheet.comments ?? []) {
    for (const marker of [comment.anchor?.from, comment.anchor?.to]) {
      if (!marker) continue;
      const coordinate = change.axis === "row" ? marker.row + 1 : marker.col + 1;
      const mapped = transformAddress(coordinate, change);
      if (mapped === undefined) {
        if (change.axis === "row") marker.row = Math.max(0, change.at - 2);
        else marker.col = Math.max(0, change.at - 2);
      } else if (change.axis === "row") marker.row = mapped - 1;
      else marker.col = mapped - 1;
    }
    for (const marker of [comment.properties?.anchor?.from, comment.properties?.anchor?.to]) {
      if (!marker) continue;
      const coordinate = change.axis === "row" ? marker.row + 1 : marker.col + 1;
      const mapped = transformAddress(coordinate, change);
      if (mapped === undefined) {
        if (change.axis === "row") marker.row = Math.max(0, change.at - 2);
        else marker.col = Math.max(0, change.at - 2);
      } else if (change.axis === "row") marker.row = mapped - 1;
      else marker.col = mapped - 1;
    }
    const clientData = comment.vmlShape?.clientData;
    if (clientData?.Anchor) {
      const values = clientData.Anchor.split(",").map((value) => Number.parseInt(value.trim(), 10));
      if (values.length === 8 && values.every(Number.isFinite)) {
        for (const index of change.axis === "row" ? [2, 6] : [0, 4]) {
          const mapped = transformAddress(values[index]! + 1, change);
          values[index] = mapped === undefined ? Math.max(0, change.at - 2) : mapped - 1;
        }
        clientData.Anchor = values.join(", ");
      }
    }
  }
  sheet.cellWatches = sheet.cellWatches?.flatMap((item) => {
    const reference = transformCellReference(item.reference, change);
    return reference ? [{ ...item, reference }] : [];
  });
  if (sheet.sheetView?.topLeftCell)
    sheet.sheetView = {
      ...sheet.sheetView,
      topLeftCell: transformCellReference(sheet.sheetView.topLeftCell, change),
    };
  if (sheet.freezePanes) {
    const key = change.axis === "row" ? "row" : "col";
    const boundary = sheet.freezePanes[key] ?? 0;
    sheet.freezePanes = {
      ...sheet.freezePanes,
      ...(boundary > 0 ? { [key]: transformPaneBoundary(boundary, change) } : {}),
      ...(sheet.freezePanes.topLeftCell
        ? { topLeftCell: transformCellReference(sheet.freezePanes.topLeftCell, change) }
        : {}),
    };
  }
  for (const selection of sheet.selection ?? []) {
    if (selection.activeCell)
      selection.activeCell = transformCellReference(selection.activeCell, change);
    if (selection.sqref) selection.sqref = transformSqref(selection.sqref) ?? "";
  }
  for (const customView of sheet.customSheetViews ?? []) {
    const viewRowBreaks = transformPageBreaks(customView.rowBreaks, "row", change);
    if (viewRowBreaks) customView.rowBreaks = viewRowBreaks;
    else delete customView.rowBreaks;
    const viewColBreaks = transformPageBreaks(customView.colBreaks, "column", change);
    if (viewColBreaks) customView.colBreaks = viewColBreaks;
    else delete customView.colBreaks;
    if (customView.autoFilter) {
      const ref = transformRangeReference(
        typeof customView.autoFilter === "string"
          ? customView.autoFilter
          : customView.autoFilter.ref,
        change,
      );
      if (ref)
        customView.autoFilter =
          typeof customView.autoFilter === "string"
            ? ref
            : {
                ...customView.autoFilter,
                ref,
                ...(customView.autoFilter.sortState
                  ? { sortState: transformSortState(customView.autoFilter.sortState) }
                  : {}),
              };
      else delete customView.autoFilter;
    }
    if (customView.topLeftCell)
      customView.topLeftCell = transformCellReference(customView.topLeftCell, change);
    if (customView.pane?.topLeftCell)
      customView.pane = {
        ...customView.pane,
        topLeftCell: transformCellReference(customView.pane.topLeftCell, change),
      };
    if (customView.selection)
      for (const selection of customView.selection) {
        if (selection.activeCell)
          selection.activeCell = transformCellReference(selection.activeCell, change);
        if (selection.sqref) selection.sqref = transformSqref(selection.sqref) ?? "";
      }
  }
  if (sheet.dimension) {
    const dimension = transformReference(sheet.dimension);
    if (dimension) sheet.dimension = dimension;
    else delete sheet.dimension;
  }

  const rowBreaks = transformPageBreaks(sheet.rowBreaks, "row", change);
  if (rowBreaks) sheet.rowBreaks = rowBreaks;
  else delete sheet.rowBreaks;
  const colBreaks = transformPageBreaks(sheet.colBreaks, "column", change);
  if (colBreaks) sheet.colBreaks = colBreaks;
  else delete sheet.colBreaks;
}
