// Table projection: direct tblPr over the table style — widths, insets,
// borders, per-row height/header/cantSplit, and vertical merges expanded
// into the engine's rowspan shape.

import {
  twipToPx,
  type LayoutBorderEdge,
  type LayoutCellInsets,
  type LayoutTable,
  type LayoutTableWidth,
} from "@docen/layout";
import type { TableCellOptions, TableOptions } from "@office-open/docx";

import { resolveThemedColor } from "../extensions/utils";
import { indexTableStyles, mergeTableStyleParagraph } from "../style-cascade";
import type { ProjectContext } from "./context";
import { eighthPtToPx, isRecord, measureTwip, num, type LayoutCell, type Rec } from "./guards";
import { projectChild } from "./page";

// ── table projection ──

function toTableWidth(w: unknown): LayoutTableWidth | undefined {
  if (!isRecord(w)) return undefined;
  if (w.type === "auto" || w.type === "nil") return undefined;
  if (w.type === "percent") {
    const size = w.size;
    const pct =
      typeof size === "string" && size.endsWith("%") ? Number(size.slice(0, -1)) : num(size);
    if (pct != null && Number.isFinite(pct)) return { type: "percent", percent: pct };
    return undefined;
  }
  const tw = measureTwip(w.size);
  return tw != null && tw > 0 ? { type: "px", px: twipToPx(tw) } : undefined;
}

function toCellInsets(m: unknown): LayoutCellInsets | undefined {
  if (!isRecord(m)) return undefined;
  const side = (v: unknown): number | undefined => {
    const size = isRecord(v) ? measureTwip(v.size) : undefined;
    return size != null ? twipToPx(size) : undefined;
  };
  const insets = {
    top: side(m.top),
    right: side(m.right),
    bottom: side(m.bottom),
    left: side(m.left),
  };
  return insets.top != null || insets.right != null || insets.bottom != null || insets.left != null
    ? insets
    : undefined;
}

/** Word's application default when neither the table nor its style declares
 *  w:tblCellMar: 108 twips left/right, 0 top/bottom. Without it cells wrap at
 *  the full column width and their text paints over the borders. */
const WORD_DEFAULT_CELL_INSETS: LayoutCellInsets = {
  left: twipToPx(108),
  right: twipToPx(108),
};

type CellBorders = NonNullable<LayoutCell["borders"]>;
type TableRow = Extract<NonNullable<TableOptions["rows"]>[number], { cells: unknown[] }>;

/** Row-level SDT/custom-XML wrappers are semantic containers, not layout rows. */
function flattenRows(values: readonly unknown[]): TableRow[] {
  return values.flatMap((value): TableRow[] => {
    if (!isRecord(value)) return [];
    if ("cells" in value) return [value as unknown as TableRow];
    const sdt = isRecord(value.sdt) ? value.sdt : undefined;
    if (Array.isArray(sdt?.content)) return flattenRows(sdt.content);
    const customXml = isRecord(value.customXml) ? value.customXml : undefined;
    return Array.isArray(customXml?.children) ? flattenRows(customXml.children) : [];
  });
}

/** One w:tcBorders/w:tblBorders edge → px + color (nil/none survive as declared
 *  zero-weight edges; the conflict resolver skips them). */
function toBorderEdge(
  v: unknown,
  themeColors: ProjectContext["themeColors"],
): LayoutBorderEdge | undefined {
  if (!isRecord(v)) return undefined;
  const size = num(v.size);
  const color = resolveThemedColor(v, themeColors);
  return {
    style: typeof v.style === "string" ? v.style : undefined,
    px: size != null ? eighthPtToPx(size) : undefined,
    color,
  };
}

function toBorders(
  b: unknown,
  themeColors: ProjectContext["themeColors"],
): CellBorders | undefined {
  if (!isRecord(b)) return undefined;
  const out = {
    top: toBorderEdge(b.top, themeColors),
    right: toBorderEdge(b.right, themeColors),
    bottom: toBorderEdge(b.bottom, themeColors),
    left: toBorderEdge(b.left, themeColors),
  };
  return out.top || out.right || out.bottom || out.left ? out : undefined;
}

/** w:tblBorders → the engine's table-level defaults, merging the direct
 *  tblPr borders over the table style's per side. */
function toTableBorders(
  direct: unknown,
  styleTable: unknown,
  themeColors: ProjectContext["themeColors"],
): LayoutTable["borders"] | undefined {
  const d = isRecord(direct) ? direct : undefined;
  const s = isRecord(styleTable)
    ? isRecord(styleTable.borders)
      ? styleTable.borders
      : undefined
    : undefined;
  if (!d && !s) return undefined;
  const edge = (side: string): LayoutBorderEdge | undefined =>
    toBorderEdge(d?.[side], themeColors) ?? toBorderEdge(s?.[side], themeColors);
  const out = {
    top: edge("top"),
    bottom: edge("bottom"),
    left: edge("left"),
    right: edge("right"),
    insideHorizontal: edge("insideHorizontal"),
    insideVertical: edge("insideVertical"),
  };
  return out.top ||
    out.bottom ||
    out.left ||
    out.right ||
    out.insideHorizontal ||
    out.insideVertical
    ? out
    : undefined;
}

function projectCell(
  c: TableCellOptions,
  ctx: ProjectContext,
  rowspan?: number,
  colspan?: number,
): LayoutCell {
  const width = toTableWidth(c.width);
  const shd = isRecord(c.shading) ? c.shading : undefined;
  const fill =
    shd && shd.type !== "nil"
      ? (resolveThemedColor({ ...shd, themeColor: shd.themeFill }, ctx.themeColors) ??
        (typeof shd.fill === "string" && shd.fill !== "auto" ? shd.fill : undefined))
      : undefined;
  return {
    colspan: colspan ?? c.columnSpan,
    rowspan: rowspan ?? 1,
    widthPx: width?.type === "px" ? width.px : undefined,
    insets: toCellInsets(c.margins),
    borders: toBorders(c.borders, ctx.themeColors),
    fill,
    verticalAlign:
      c.verticalAlign === "center" || c.verticalAlign === "bottom" ? c.verticalAlign : undefined,
    blocks: [],
  };
}

/** Expand OOXML vertical merges into the layout's rowspan shape — the single
 *  projection point where the two models meet. A `restart` cell absorbs every
 *  `continue` cell below it in the same grid columns: the continuation rows
 *  drop those cells (OOXML gives them just an empty <w:p>/) and the restart's
 *  rowspan counts them. Returns the merged-cell rowspan per restart cell. */
function collectRowSpans(rows: { cells: unknown[] }[]): Map<TableCellOptions, number> {
  const spans = new Map<TableCellOptions, number>();
  // Grid column → the restart cell currently absorbing continuations below.
  const open = new Map<number, TableCellOptions>();
  for (const row of rows) {
    let col = 0;
    for (const raw of row.cells) {
      if (!isRecord(raw) || !("children" in raw)) continue;
      const cell = raw as unknown as TableCellOptions;
      const span = cell.columnSpan ?? 1;
      if (cell.verticalMerge === "continue") {
        const owner = open.get(col);
        if (owner) spans.set(owner, (spans.get(owner) ?? 1) + 1);
      } else if (cell.verticalMerge === "restart") {
        spans.set(cell, 1);
        for (let c = col; c < col + span; c++) open.set(c, cell);
        col += span;
        continue;
      } else {
        for (let c = col; c < col + span; c++) open.delete(c);
        col += span;
        continue;
      }
      col += span;
    }
  }
  return spans;
}

/** A table cell may be wrapped by SDT/custom-XML containers; only the inner
 * `w:tc` carries the projection's cell properties. */
function flattenCells(values: readonly unknown[]): TableCellOptions[] {
  return values.flatMap((value): TableCellOptions[] => {
    if (!isRecord(value)) return [];
    if ("children" in value) return [value as unknown as TableCellOptions];
    const sdt = isRecord(value.sdt) ? value.sdt : undefined;
    if (Array.isArray(sdt?.cells)) return flattenCells(sdt.cells);
    const customXml = isRecord(value.customXml) ? value.customXml : undefined;
    return Array.isArray(customXml?.children) ? flattenCells(customXml.children) : [];
  });
}

/** Fold horizontal merge continuations into their restart cell. OOXML's
 *  hMerge uses placeholders in the same row, unlike columnSpan's explicit
 *  width; the restart's colspan must therefore absorb each continuation's
 *  grid width. A continuation without a restart is a malformed placeholder. */
function collectHorizontalSpans(rows: { cells: unknown[] }[]): Map<TableCellOptions, number> {
  const spans = new Map<TableCellOptions, number>();
  for (const row of rows) {
    let owner: TableCellOptions | undefined;
    let col = 0;
    for (const raw of row.cells) {
      if (!isRecord(raw) || !("children" in raw)) continue;
      const cell = raw as unknown as TableCellOptions;
      const span = cell.columnSpan ?? 1;
      if (cell.horizontalMerge === "restart") {
        owner = cell;
        spans.set(cell, span);
      } else if (cell.horizontalMerge === "continue") {
        if (owner) spans.set(owner, (spans.get(owner) ?? 1) + span);
      } else {
        owner = undefined;
      }
      col += span;
    }
    void col;
  }
  return spans;
}

interface ProjectedTableCell {
  source: TableCellOptions;
  target: LayoutCell;
}

interface ProjectedTableFrame {
  cells: ProjectedTableCell[];
  cellIndex: number;
  childIndex: number;
  context: ProjectContext;
  table: LayoutTable;
}

function projectTableFrame(t: TableOptions, ctx: ProjectContext): ProjectedTableFrame {
  const cellContext = t.style
    ? { ...ctx, tableStyleParagraph: mergeTableStyleParagraph(ctx.styles?.tableStyles, t.style) }
    : ctx;
  // Only cell rows project; vMerge continuation cells fold into their restart.
  const cellRows = flattenRows(t.rows ?? []);
  const expandedRows = cellRows.map((row) => ({ ...row, cells: flattenCells(row.cells) }));
  const rowSpans = collectRowSpans(expandedRows);
  const horizontalSpans = collectHorizontalSpans(expandedRows);
  const rows: LayoutTable["rows"] = [];
  const projectedCells: ProjectedTableCell[] = [];
  for (const row of expandedRows) {
    const trHeight: Rec = isRecord(row.height) ? row.height : {};
    const heightValue = measureTwip(trHeight.value);
    const height =
      heightValue != null && heightValue > 0
        ? {
            rule: trHeight.rule === "exact" ? ("exact" as const) : ("atLeast" as const),
            px: twipToPx(heightValue),
          }
        : undefined;
    const cells = row.cells
      .filter((cell) => cell.verticalMerge !== "continue")
      .filter((cell) => cell.horizontalMerge !== "continue" || horizontalSpans.has(cell))
      .map((cell) => {
        const target = projectCell(
          cell,
          cellContext,
          rowSpans.get(cell),
          horizontalSpans.get(cell) ?? cell.columnSpan,
        );
        projectedCells.push({ source: cell, target });
        return target;
      });
    rows.push({
      cells,
      height,
      tableHeader: row.tableHeader || undefined,
      cantSplit: row.cantSplit || undefined,
    });
  }

  const columnWidthsPx = t.columnWidths?.map((w) => twipToPx(measureTwip(w) ?? 0));
  const styleTable = t.style ? indexTableStyles(ctx.styles).get(t.style)?.table : undefined;
  const alignment = t.alignment ?? styleTable?.alignment;
  // w:tblInd — only dxa carries an absolute indent (auto/nil are no-ops,
  // percent has no px position); Word allows negatives (the table reaches
  // into the leading margin).
  const indentType = isRecord(t.indent) ? t.indent.type : undefined;
  const indentRaw = isRecord(t.indent) ? t.indent.size : undefined;
  const indentTwips =
    indentType === "auto" || indentType === "nil" || indentType === "percent"
      ? undefined
      : measureTwip(indentRaw);
  const indentPx = indentTwips ? twipToPx(indentTwips) : undefined;
  return {
    cells: projectedCells,
    cellIndex: 0,
    childIndex: 0,
    context: cellContext,
    table: {
      kind: "table",
      width: toTableWidth(t.width),
      layout: t.layout,
      align:
        alignment === "center"
          ? "center"
          : alignment === "right" || alignment === "end"
            ? "right"
            : undefined,
      indentPx,
      columnWidthsPx: columnWidthsPx && columnWidthsPx.length > 0 ? columnWidthsPx : undefined,
      cellInsets: toCellInsets(t.margins) ?? WORD_DEFAULT_CELL_INSETS,
      borders: toTableBorders(t.borders, styleTable, ctx.themeColors),
      rows,
    },
  };
}

export function projectTable(t: TableOptions, ctx: ProjectContext): LayoutTable {
  const root = projectTableFrame(t, ctx);
  const pending = [root];

  while (pending.length > 0) {
    const frame = pending[pending.length - 1]!;
    if (frame.cellIndex >= frame.cells.length) {
      pending.pop();
      continue;
    }

    const { source, target } = frame.cells[frame.cellIndex]!;
    if (frame.childIndex >= source.children.length) {
      frame.cellIndex++;
      frame.childIndex = 0;
      continue;
    }

    const child = source.children[frame.childIndex++]!;
    if ("table" in child) {
      const nested = projectTableFrame(child.table, frame.context);
      target.blocks.push(nested.table);
      pending.push(nested);
      continue;
    }

    const projected = projectChild(child, frame.context);
    if (Array.isArray(projected)) target.blocks.push(...projected);
    else if (projected) target.blocks.push(projected);
  }

  return root.table;
}
