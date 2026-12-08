import { ptToPx } from "@docen/layout";
import {
  columnToLetter,
  type CellOptions,
  type WorkbookOptions,
  type WorksheetOptions,
} from "@office-open/xlsx";

import { frozenPaneOf, indexAtOffset, SHEET_BOUNDS, visibleAxisIndices } from "./axis";
import {
  borderKey,
  cellEntry,
  cellTextAlign,
  displayCell,
  fillColorOf,
  richTextOf,
  type BorderSide,
  type CellColor,
  type CellStyle,
} from "./cell";
import { paintWorksheetDrawings } from "./drawing-paint";
import { worksheetBackgroundSourceOf, type WorksheetDrawingMetrics } from "./drawings";
import { containsCell, parseCellRange, type CellRange } from "./range";
import { richTextLinesOf, type RichTextStyle } from "./rich-text";
import type { WorksheetMetrics, WorksheetScene, WorksheetSurface } from "./surface";

export interface WorksheetGrid {
  sheet: WorksheetOptions;
  theme?: WorkbookOptions["theme"];
  selectedRange: CellRange;
  additionalSelections: readonly CellRange[];
  activeCell: { row: number; column: number };
  formulaRange?: CellRange;
  gridlines: boolean;
  headings: boolean;
  date1904: boolean;
  cellAt: (row: number, column: number) => CellOptions;
  styleOf: (
    cell: CellOptions,
    row: number,
    column: number,
    layer: "base" | "effective",
  ) => CellStyle | undefined;
  colorOf: (color: CellColor | undefined, fallback: string) => string;
}

export function paintWorksheetGrid(
  scene: WorksheetScene,
  metrics: WorksheetMetrics,
  viewport: ReturnType<WorksheetSurface["layout"]>,
  grid: WorksheetGrid,
): void {
  const {
    sheet,
    selectedRange,
    additionalSelections,
    activeCell,
    formulaRange,
    gridlines,
    headings,
    date1904,
    cellAt,
    styleOf,
    colorOf,
  } = grid;
  const bounds = SHEET_BOUNDS;
  const { rows: frozenRows, columns: frozenColumns } = frozenPaneOf(sheet, bounds);
  const {
    width: viewportWidth,
    height: viewportHeight,
    frozenX,
    frozenY,
    scrollX,
    scrollY,
    contentScrollX,
    contentScrollY,
  } = viewport;
  const { app, runtime, measure: measureContext } = scene;
  const { Line, Rect, Text } = runtime.leafer;
  const measureCellText = (value: string, style: CellStyle | undefined): number => {
    const fontSize = ptToPx(style?.font?.size ?? 11);
    const fontFamily = style?.font?.font ?? "Arial";
    const fontWeight = style?.font?.bold ? "bold " : "";
    const fontStyle = style?.font?.italic ? "italic " : "";
    if (measureContext) {
      measureContext.font = `${fontStyle}${fontWeight}${fontSize}px ${fontFamily}`;
      return measureContext.measureText(value).width;
    }
    return value.length * fontSize * 0.55;
  };
  const tree = app.tree;
  tree.clear();
  const cellTextNodes: Array<Parameters<typeof tree.add>[0]> = [];
  const width = metrics.width;
  const height = metrics.height;
  tree.add(new Rect({ x: -scrollX, y: -scrollY, width, height, fill: "#ffffff" }));
  const backgroundSource = sheet.backgroundImage
    ? worksheetBackgroundSourceOf(sheet.backgroundImage)
    : undefined;
  if (backgroundSource)
    tree.add(
      new Rect({
        x: -scrollX,
        y: -scrollY,
        width,
        height,
        fill: { type: "image", url: backgroundSource, mode: "repeat", repeat: true },
        hittable: false,
      }),
    );
  const firstColumn = Math.max(
    frozenColumns + 1,
    (indexAtOffset(
      frozenColumns === 0 ? Math.max(metrics.rowHeaderWidth, scrollX) : frozenX + contentScrollX,
      metrics.columnX,
      metrics.columnWidth,
      bounds.columns,
    ) ?? 1) - 2,
  );
  const lastColumn = Math.min(
    bounds.columns,
    (indexAtOffset(
      contentScrollX + viewportWidth,
      metrics.columnX,
      metrics.columnWidth,
      bounds.columns,
    ) ?? bounds.columns) + 2,
  );
  const firstRow = Math.max(
    frozenRows + 1,
    (indexAtOffset(
      frozenRows === 0 ? Math.max(metrics.headerHeight, scrollY) : frozenY + contentScrollY,
      metrics.rowY,
      metrics.rowHeight,
      bounds.rows,
    ) ?? 1) - 2,
  );
  const lastRow = Math.min(
    bounds.rows,
    (indexAtOffset(contentScrollY + viewportHeight, metrics.rowY, metrics.rowHeight, bounds.rows) ??
      bounds.rows) + 2,
  );
  const merges = (sheet.mergeCells ?? []).flatMap((merge) => {
    const range = parseCellRange(merge.ref);
    return range ? [range] : [];
  });
  const visibleMerges = merges.filter(
    (range) =>
      range.endRow >= firstRow &&
      range.startRow <= lastRow &&
      range.endColumn >= firstColumn &&
      range.startColumn <= lastColumn,
  );
  const renderColumns = new Set([
    0,
    ...visibleAxisIndices(firstColumn, lastColumn, metrics.columnX, metrics.columnWidth),
    ...visibleAxisIndices(1, frozenColumns, metrics.columnX, metrics.columnWidth, viewportWidth),
  ]);
  const renderRows = new Set([
    ...visibleAxisIndices(firstRow, lastRow, metrics.rowY, metrics.rowHeight),
    ...visibleAxisIndices(1, frozenRows, metrics.rowY, metrics.rowHeight, viewportHeight),
  ]);
  for (const range of visibleMerges) {
    renderColumns.add(range.startColumn);
    renderRows.add(range.startRow);
  }
  const orderedColumns = [...renderColumns].sort(
    (left, right) =>
      Number(left === 0 || left <= frozenColumns) - Number(right === 0 || right <= frozenColumns) ||
      left - right,
  );
  const orderedRows = [...renderRows].sort(
    (left, right) => Number(left <= frozenRows) - Number(right <= frozenRows) || left - right,
  );
  const tableRanges = (sheet.tables ?? []).flatMap((table) => {
    const range = parseCellRange(table.ref);
    return range ? [{ table, range }] : [];
  });
  const selectedRanges = [selectedRange, ...additionalSelections];
  const columnHeaderSelected = (column: number): boolean =>
    selectedRanges.some((range) => range.startColumn <= column && column <= range.endColumn);
  const rowHeaderSelected = (row: number): boolean =>
    selectedRanges.some((range) => range.startRow <= row && row <= range.endRow);
  for (const row of orderedRows) {
    const y = viewport.rowY(row);
    const rowHeight = metrics.rowHeight(row);
    if (rowHeight === 0) continue;
    for (const column of orderedColumns) {
      if (column === 0) continue;
      const x = viewport.columnX(column);
      const columnWidth = metrics.columnWidth(column);
      if (columnWidth === 0) continue;
      const range = merges.find((merge) => containsCell(merge, row, column));
      if (range && (range.startRow !== row || range.startColumn !== column)) continue;
      const cellWidth = range
        ? metrics.rangeWidth(range.startColumn, range.endColumn)
        : columnWidth;
      const cellHeight = range ? metrics.rangeHeight(range.startRow, range.endRow) : rowHeight;
      const cell = cellAt(row, column);
      const hyperlink = sheet.hyperlinks?.find(
        (link) => link.cell === `${columnToLetter(column)}${row}`,
      );
      const hyperlinkColor = hyperlink ? "#0563c1" : undefined;
      const selected =
        containsCell(selectedRange, row, column) ||
        additionalSelections.some((selection) => containsCell(selection, row, column));
      const active = row === activeCell.row && column === activeCell.column;
      const referenced = formulaRange && containsCell(formulaRange, row, column);
      const style = styleOf(cell, row, column, "effective");
      const styledTable = tableRanges.find(({ range: tableRange }) =>
        containsCell(tableRange, row, column),
      );
      const headerRows = styledTable?.table.headerRowCount ?? 1;
      const tableHeader =
        styledTable !== undefined && row < styledTable.range.startRow + headerRows;
      const tableStripe =
        styledTable !== undefined &&
        !tableHeader &&
        styledTable.table.style?.showRowStripes !== false &&
        (row - styledTable.range.startRow - headerRows) % 2 === 0;
      const tableFill = tableHeader ? "#5b9bd5" : tableStripe ? "#deebf7" : undefined;
      tree.add(
        new Rect({
          x,
          y,
          width: cellWidth,
          height: cellHeight,
          fill:
            selected || style?.fill !== undefined
              ? selected
                ? "#eef6ff"
                : fillColorOf(style, colorOf, backgroundSource !== undefined)
              : (tableFill ?? fillColorOf(style, colorOf, backgroundSource !== undefined)),
          stroke: referenced
            ? "#8250df"
            : active
              ? "#0f6cbd"
              : selected
                ? "#7db7e8"
                : gridlines
                  ? "#e2e5e9"
                  : "#ffffff",
          strokeWidth: active || referenced ? 2 : selected ? 1 : gridlines ? 1 : 0,
        }),
      );
      if (style?.border || range) {
        const drawBorder = (
          side: BorderSide,
          edgeRow: number,
          edgeColumn: number,
          points: number[],
        ): void => {
          const anchorSide = style?.border?.[borderKey(style, side)];
          let logical = anchorSide;
          if (edgeRow !== row || edgeColumn !== column) {
            const edge = styleOf(cellAt(edgeRow, edgeColumn), edgeRow, edgeColumn, "base");
            logical = edge?.border?.[borderKey(edge, side)] ?? anchorSide;
          }
          if (!logical?.style || logical.style === "none") return;
          const color = colorOf(logical.color, "#000000");
          const width = logical.style === "thick" ? 3 : logical.style === "medium" ? 2 : 1;
          const dashPattern =
            logical.style === "dashed" || logical.style === "mediumDashed"
              ? [4, 3]
              : logical.style === "dotted"
                ? [1, 2]
                : logical.style === "dashDot" || logical.style === "mediumDashDot"
                  ? [4, 2, 1, 2]
                  : logical.style === "dashDotDot" || logical.style === "mediumDashDotDot"
                    ? [4, 2, 1, 2, 1, 2]
                    : logical.style === "slantDashDot"
                      ? [4, 2, 1, 2]
                      : undefined;
          const drawLine = (offset: number, thickness: number): void => {
            const horizontal = side === "top" || side === "bottom";
            const adjusted = horizontal
              ? [points[0], points[1] + offset, points[2], points[3] + offset]
              : [points[0] + offset, points[1], points[2] + offset, points[3]];
            tree.add(
              new Line({
                points: adjusted,
                stroke: color,
                strokeWidth: thickness,
                dashPattern,
              }),
            );
          };
          if (logical.style === "double") {
            drawLine(-width / 2, 1);
            drawLine(width / 2, 1);
          } else drawLine(0, width);
        };
        if (range) {
          for (const edgeColumn of orderedColumns) {
            if (edgeColumn < column || edgeColumn > range.endColumn) continue;
            const left = x + metrics.columnX(edgeColumn) - metrics.columnX(column);
            const right = left + metrics.columnWidth(edgeColumn);
            drawBorder("top", row, edgeColumn, [left, y, right, y]);
            drawBorder("bottom", range.endRow, edgeColumn, [
              left,
              y + cellHeight,
              right,
              y + cellHeight,
            ]);
          }
          for (const edgeRow of orderedRows) {
            if (edgeRow < row || edgeRow > range.endRow) continue;
            const top = y + metrics.rowY(edgeRow) - metrics.rowY(row);
            const bottom = top + metrics.rowHeight(edgeRow);
            drawBorder("left", edgeRow, column, [x, top, x, bottom]);
            drawBorder("right", edgeRow, range.endColumn, [
              x + cellWidth,
              top,
              x + cellWidth,
              bottom,
            ]);
          }
        } else {
          drawBorder("top", row, column, [x, y, x + cellWidth, y]);
          drawBorder("bottom", row, column, [x, y + cellHeight, x + cellWidth, y + cellHeight]);
          drawBorder("left", row, column, [x, y, x, y + cellHeight]);
          drawBorder("right", row, column, [x + cellWidth, y, x + cellWidth, y + cellHeight]);
        }
      }
      let text = sheet.sheetView?.showFormulas
        ? cellEntry(cell, date1904)
        : sheet.sheetView?.showZeros === false && cell.value === 0
          ? ""
          : displayCell(cell, style, date1904);
      const richText = sheet.sheetView?.showFormulas ? undefined : richTextOf(cell);
      const textFill =
        hyperlinkColor ??
        (tableHeader && !style?.font?.color ? "#ffffff" : colorOf(style?.font?.color, "#242424"));
      if (richText?.runs?.length) {
        const baseFontSize = ptToPx(style?.font?.size ?? 11);
        const availableWidth = cellWidth - 14;
        const fontFor = (segment: RichTextStyle): string =>
          `${segment.fontStyle} ${segment.fontWeight} ${segment.fontSize}px ${segment.fontFamily ?? "Arial"}`;
        const measure = (value: string, segment: RichTextStyle): number => {
          if (!measureContext) return value.length * segment.fontSize * 0.55;
          measureContext.font = fontFor(segment);
          return measureContext.measureText(value).width;
        };
        const baseSegment: RichTextStyle = {
          fontSize: baseFontSize,
          fontFamily: style?.font?.font,
          fontWeight: style?.font?.bold ? "bold" : "normal",
          fontStyle: style?.font?.italic ? "italic" : "normal",
          fill: textFill,
          ...(style?.font?.underline || style?.font?.strike
            ? {
                textDecoration: style.font.underline
                  ? style.font.strike
                    ? "under-delete"
                    : "under"
                  : "delete",
              }
            : hyperlink && !style?.font?.underline
              ? { textDecoration: "under" as const }
              : {}),
          ...(style?.font?.vertAlign === "superscript" || style?.font?.vertAlign === "subscript"
            ? { verticalAlign: style.font.vertAlign }
            : {}),
        };
        const lines = richTextLinesOf(
          richText.runs,
          baseSegment,
          availableWidth,
          style?.alignment?.wrapText === true,
          colorOf,
          measure,
        );
        const totalHeight = lines.reduce((height, current) => height + current.height, 0);
        let lineY =
          style?.alignment?.vertical === "center"
            ? y + Math.max(2, (cellHeight - totalHeight) / 2)
            : (style?.alignment?.vertical ?? "bottom") === "bottom"
              ? y + Math.max(2, cellHeight - totalHeight - 3)
              : y + 5;
        for (const current of lines) {
          const alignOffset =
            style?.alignment?.horizontal === "center"
              ? Math.max(0, (availableWidth - current.width) / 2)
              : style?.alignment?.horizontal === "right"
                ? Math.max(0, availableWidth - current.width)
                : 0;
          let segmentX = x + 7 + alignOffset;
          for (const segment of current.segments) {
            tree.add(
              new Text({
                x: segmentX,
                y:
                  lineY +
                  (segment.verticalAlign === "superscript"
                    ? -current.height * 0.2
                    : segment.verticalAlign === "subscript"
                      ? current.height * 0.15
                      : 0),
                text: segment.text,
                fill: segment.fill,
                fontSize: segment.fontSize,
                fontFamily: segment.fontFamily,
                fontWeight: segment.fontWeight,
                fontStyle: segment.fontStyle,
                ...(segment.textDecoration ? { textDecoration: segment.textDecoration } : {}),
                width: segment.width,
                height: current.height,
                overflow: "show",
                hittable: false,
              }),
            );
            segmentX += segment.width;
          }
          lineY += current.height;
        }
      } else if (text) {
        const availableWidth = Math.max(0, cellWidth - 14);
        const textWidth = measureCellText(text, style);
        const numericValue =
          !sheet.sheetView?.showFormulas &&
          (typeof cell.value === "number" || cell.value instanceof Date);
        const canOverflow =
          !style?.alignment?.wrapText &&
          style?.alignment?.horizontal !== "center" &&
          style?.alignment?.horizontal !== "right" &&
          typeof cell.value === "string";
        let textBoxWidth = availableWidth;
        if (canOverflow && textWidth > availableWidth) {
          for (let nextColumn = column + 1; nextColumn <= bounds.columns; nextColumn += 1) {
            if (displayCell(cellAt(row, nextColumn), undefined, date1904).trim() !== "") break;
            const nextWidth = metrics.columnWidth(nextColumn);
            if (nextWidth === 0) break;
            textBoxWidth += nextWidth;
            if (textBoxWidth >= textWidth) break;
          }
        }
        const fits = textWidth <= textBoxWidth;
        if (numericValue && !fits && !style?.alignment?.wrapText)
          text = "#".repeat(
            Math.max(
              3,
              Math.ceil(availableWidth / Math.max(1, ptToPx(style?.font?.size ?? 11) * 0.6)),
            ),
          );
        cellTextNodes.push(
          new Text({
            x: x + 7,
            y: y + 1,
            text,
            fill: textFill,
            fontSize: ptToPx(style?.font?.size ?? 11),
            fontFamily: style?.font?.font,
            fontWeight: style?.font?.bold ? "bold" : "normal",
            fontStyle: style?.font?.italic ? "italic" : "normal",
            ...(hyperlink && !style?.font?.underline ? { textDecoration: "under" } : {}),
            textAlign: cellTextAlign(cell, style, sheet.sheetView?.showFormulas),
            width: textBoxWidth,
            height: Math.max(0, cellHeight - 2),
            textWrap: style?.alignment?.wrapText ? "break" : "none",
            verticalAlign:
              style?.alignment?.vertical === "center"
                ? "middle"
                : style?.alignment?.vertical === "top"
                  ? "top"
                  : "bottom",
            overflow: fits || canOverflow || numericValue ? "show" : "ellipsis",
            hittable: false,
          }),
        );
      }
    }
  }
  for (const textNode of cellTextNodes) tree.add(textNode);
  const drawingMetrics: WorksheetDrawingMetrics = {
    originX: metrics.rowHeaderWidth - contentScrollX,
    originY: metrics.headerHeight - contentScrollY,
    columnX: viewport.columnX,
    columnWidth: metrics.columnWidth,
    rowY: viewport.rowY,
    rowHeight: metrics.rowHeight,
  };
  paintWorksheetDrawings(tree, runtime, sheet, drawingMetrics, viewport, grid.theme);
  for (const column of orderedColumns) {
    const columnWidth = column === 0 ? metrics.rowHeaderWidth : metrics.columnWidth(column);
    if (column > 0 && columnWidth === 0) continue;
    const x = column === 0 ? 0 : viewport.columnX(column);
    tree.add(
      new Rect({
        x,
        y: 0,
        width: columnWidth,
        height: metrics.headerHeight,
        fill: columnHeaderSelected(column) ? "#dbeafe" : headings ? "#f4f6f8" : "#ffffff",
        stroke: headings ? "#d9dce1" : "#ffffff",
        strokeWidth: headings ? 1 : 0,
      }),
    );
    if (column > 0 && headings)
      tree.add(
        new Text({
          x: x + 5,
          y: 0,
          text: columnToLetter(column),
          fill: "#5f6368",
          fontSize: 12,
          width: columnWidth - 10,
          height: metrics.headerHeight,
          textAlign: "center",
          verticalAlign: "middle",
          hittable: false,
        }),
      );
  }
  for (const row of orderedRows) {
    const y = viewport.rowY(row);
    const rowHeight = metrics.rowHeight(row);
    if (rowHeight === 0) continue;
    tree.add(
      new Rect({
        x: 0,
        y,
        width: metrics.rowHeaderWidth,
        height: rowHeight,
        fill: rowHeaderSelected(row) ? "#dbeafe" : headings ? "#f4f6f8" : "#ffffff",
        stroke: headings ? "#d9dce1" : "#ffffff",
        strokeWidth: headings ? 1 : 0,
      }),
    );
    if (headings)
      tree.add(
        new Text({
          x: 5,
          y,
          text: String(row),
          fill: "#5f6368",
          fontSize: 12,
          width: Math.max(0, metrics.rowHeaderWidth - 10),
          height: rowHeight,
          textAlign: "center",
          verticalAlign: "middle",
          hittable: false,
        }),
      );
  }
  if (additionalSelections.length === 0) {
    const handleX =
      viewport.columnX(selectedRange.endColumn) + metrics.columnWidth(selectedRange.endColumn);
    const handleY = viewport.rowY(selectedRange.endRow) + metrics.rowHeight(selectedRange.endRow);
    tree.add(
      new Rect({
        x: handleX - 3,
        y: handleY - 3,
        width: 6,
        height: 6,
        fill: "#0f6cbd",
        stroke: "#ffffff",
        strokeWidth: 1,
        hittable: false,
      }),
    );
  }
  app.forceRender();
}
