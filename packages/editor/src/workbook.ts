import { attr, css, customElement, FASTElement, html } from "@microsoft/fast-element";
import {
  columnToLetter,
  generateWorkbook,
  parseA1Cell,
  parseWorkbook,
  type CellOptions,
  type WorkbookOptions,
  type WorksheetOptions,
} from "@office-open/xlsx";
import type { App as LeaferApp } from "leafer-ui";

type WorkbookInput = Uint8Array | ArrayBuffer | Blob;
const ROW_HEIGHT = 24;
const COLUMN_WIDTH = 96;
const ROW_HEADER_WIDTH = 42;
const MIN_ROWS = 20;
const MIN_COLUMNS = 12;

interface CellEdit {
  cell: CellOptions;
  before: CellOptions;
  after: CellOptions;
}

type CellStyle = Exclude<NonNullable<CellOptions["style"]>, number>;
type CellColor = NonNullable<NonNullable<CellStyle["font"]>["color"]>;

interface CellRange {
  startRow: number;
  endRow: number;
  startColumn: number;
  endColumn: number;
}

const styles = css`
  :host {
    display: flex;
    min-width: 0;
    min-height: 0;
    height: 100%;
    flex-direction: column;
    background: #f8f9fb;
    color: #242424;
    font-family: "Segoe UI", system-ui, sans-serif;
    font-size: 13px;
  }
  .toolbar {
    display: flex;
    align-items: center;
    gap: 6px;
    flex: 0 0 auto;
    min-height: 42px;
    padding: 5px 10px;
    border-bottom: 1px solid #d9dce1;
    background: #fff;
  }
  button,
  input {
    font: inherit;
  }
  button {
    border: 1px solid #d5d8dd;
    border-radius: 4px;
    padding: 5px 10px;
    background: #fff;
    color: inherit;
    cursor: pointer;
  }
  button:hover:not(:disabled) {
    background: #f1f4f8;
  }
  button:disabled {
    cursor: default;
    opacity: 0.5;
  }
  .name-box {
    width: 76px;
    padding: 5px 7px;
    border: 1px solid #d5d8dd;
    border-radius: 4px;
    text-align: center;
  }
  .formula {
    flex: 1 1 auto;
    min-width: 100px;
    padding: 5px 8px;
    border: 1px solid #d5d8dd;
    border-radius: 4px;
  }
  .surface {
    display: flex;
    flex: 1 1 auto;
    min-height: 0;
    min-width: 0;
    flex-direction: column;
    overflow: hidden;
  }
  .grid-wrap {
    flex: 1 1 auto;
    min-height: 0;
    min-width: 0;
    overflow: auto;
    background: #fff;
  }
  .canvas-surface {
    position: relative;
    min-width: 0;
    min-height: 0;
    outline: none;
  }
  .empty {
    display: grid;
    flex: 1 1 auto;
    place-items: center;
    color: #69717c;
  }
  .sheets {
    display: flex;
    flex: 0 0 auto;
    align-items: center;
    min-height: 34px;
    gap: 2px;
    overflow-x: auto;
    padding: 3px 8px;
    border-top: 1px solid #d9dce1;
    background: #f4f6f8;
  }
  .sheet-tab {
    flex: 0 0 auto;
    padding: 5px 12px;
    border: 0;
    border-radius: 4px 4px 0 0;
    background: transparent;
  }
  .sheet-tab[data-active="true"] {
    background: #fff;
    color: #0f6cbd;
    box-shadow: 0 -1px 0 #0f6cbd inset;
  }
  .status {
    margin-inline-start: auto;
    color: #69717c;
    font-size: 12px;
  }
  .editor {
    box-sizing: border-box;
    width: 100%;
    min-width: 60px;
    padding: 0;
    border: 0;
    outline: 2px solid #0f6cbd;
    background: #fff;
    color: inherit;
    font: inherit;
    z-index: 2;
  }
`;

const template = html<DocenWorkbook>`
  <div class="toolbar" part="toolbar">
    <button type="button" data-action="open">Open</button>
    <button type="button" data-action="save">Save</button>
    <button type="button" data-action="undo" disabled>Undo</button>
    <button type="button" data-action="redo" disabled>Redo</button>
    <input class="name-box" data-role="name" aria-label="Cell reference" value="A1" />
    <input
      class="formula"
      data-role="formula"
      aria-label="Formula bar"
      placeholder="Enter value or formula"
    />
    <input data-role="file" type="file" accept=".xlsx" hidden />
    <span class="status" data-role="status">Open an XLSX workbook</span>
  </div>
  <div class="surface">
    <div class="grid-wrap" data-role="grid">
      <div class="canvas-surface" data-role="canvas" tabindex="0" aria-label="Worksheet"></div>
    </div>
  </div>
  <div class="sheets" data-role="sheets">
    <button type="button" data-action="add-sheet" aria-label="Add worksheet">+</button>
  </div>
`;

/** `<docen-workbook>` — a workbook editor backed by `WorkbookOptions`. */
@customElement({ name: "docen-workbook", template, styles })
class DocenWorkbook extends FASTElement {
  @attr filename?: string;

  #workbook: WorkbookOptions | null = null;
  #sheetIndex = 0;
  #selected = { row: 1, column: 1 };
  #history: CellEdit[] = [];
  #redo: CellEdit[] = [];
  #app: LeaferApp | null = null;
  #leafer: typeof import("leafer-ui") | null = null;
  #leaferLoading: Promise<void> | null = null;
  #canvasUnavailable = false;
  #activeEditor: HTMLInputElement | null = null;

  connectedCallback(): void {
    super.connectedCallback();
    this.shadowRoot?.addEventListener("click", this.#onClick);
    this.shadowRoot?.addEventListener("keydown", this.#onKeyDown);
    this.shadowRoot?.addEventListener("change", this.#onChange);
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.addEventListener("pointerdown", this.#onCanvasPointerDown);
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.addEventListener("dblclick", this.#onCanvasDoubleClick);
    this.shadowRoot
      ?.querySelector<HTMLInputElement>('[data-role="formula"]')
      ?.addEventListener("change", this.#onFormulaChange);
    this.#render();
  }

  disconnectedCallback(): void {
    this.shadowRoot?.removeEventListener("click", this.#onClick);
    this.shadowRoot?.removeEventListener("keydown", this.#onKeyDown);
    this.shadowRoot?.removeEventListener("change", this.#onChange);
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.removeEventListener("pointerdown", this.#onCanvasPointerDown);
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.removeEventListener("dblclick", this.#onCanvasDoubleClick);
    this.shadowRoot
      ?.querySelector<HTMLInputElement>('[data-role="formula"]')
      ?.removeEventListener("change", this.#onFormulaChange);
    this.#app?.destroy();
    this.#app = null;
    this.#activeEditor = null;
    super.disconnectedCallback();
  }

  get workbook(): WorkbookOptions | null {
    return this.#workbook;
  }

  get activeSheet(): WorksheetOptions | null {
    return this.#workbook?.worksheets?.[this.#sheetIndex] ?? null;
  }

  getContent(): WorkbookOptions | null {
    return this.#workbook ? structuredClone(this.#workbook) : null;
  }

  setContent(content: WorkbookOptions): void {
    this.#workbook = structuredClone(content);
    this.#sheetIndex = 0;
    this.#selected = { row: 1, column: 1 };
    this.#clearHistory();
    this.#render();
    this.#dispatch("docen:ready");
  }

  async openXLSX(input: WorkbookInput): Promise<void> {
    const data =
      input instanceof Blob
        ? new Uint8Array(await input.arrayBuffer())
        : input instanceof ArrayBuffer
          ? new Uint8Array(input)
          : input;
    this.setContent(await parseWorkbook(data));
  }

  async saveXLSX(): Promise<Uint8Array> {
    if (!this.#workbook) throw new Error("No workbook is open");
    return generateWorkbook(this.#workbook);
  }

  async saveAs(filename = this.filename || "workbook.xlsx"): Promise<void> {
    const data = await this.saveXLSX();
    const bytes = new Uint8Array(data.byteLength);
    bytes.set(data);
    const url = URL.createObjectURL(
      new Blob([bytes.buffer], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      }),
    );
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = filename.endsWith(".xlsx") ? filename : `${filename}.xlsx`;
    anchor.click();
    URL.revokeObjectURL(url);
  }

  #onClick = (event: Event): void => {
    const target = event.target;
    if (!(target instanceof HTMLElement)) return;
    if (this.#activeEditor && target !== this.#activeEditor)
      this.#commitCellEdit(this.#activeEditor);
    const action = target.closest<HTMLElement>("[data-action]")?.dataset.action;
    if (action === "open")
      this.shadowRoot?.querySelector<HTMLInputElement>('[data-role="file"]')?.click();
    else if (action === "save") void this.saveAs();
    else if (action === "undo") this.#undo();
    else if (action === "redo") this.#redoEdit();
    else if (action === "add-sheet") this.#addSheet();
    else if (target.dataset.sheet) this.#selectSheet(Number(target.dataset.sheet));
  };

  #onKeyDown = (event: Event): void => {
    if (!(event instanceof KeyboardEvent)) return;
    const target = event.target;
    if (target instanceof HTMLInputElement && target.classList.contains("editor")) {
      if (event.key === "Enter") {
        event.preventDefault();
        this.#commitCellEdit(target);
      } else if (event.key === "Escape") {
        event.preventDefault();
        this.#discardCellEdit();
      }
      return;
    }
    if (target instanceof HTMLInputElement || !this.#workbook) return;
    if (event.ctrlKey && event.key.toLowerCase() === "z") {
      event.preventDefault();
      this.#undo();
      return;
    }
    if (event.ctrlKey && event.key.toLowerCase() === "y") {
      event.preventDefault();
      this.#redoEdit();
      return;
    }
    if (event.key === "F2" || event.key === "Enter") {
      event.preventDefault();
      this.#startCellEdit();
    } else if (event.key === "ArrowDown") this.#moveSelection(1, 0);
    else if (event.key === "ArrowUp") this.#moveSelection(-1, 0);
    else if (event.key === "ArrowLeft") this.#moveSelection(0, -1);
    else if (event.key === "ArrowRight") this.#moveSelection(0, 1);
  };

  #onChange = (event: Event): void => {
    const target = event.target;
    if (!(target instanceof HTMLInputElement)) return;
    if (target.dataset.role === "name") {
      const parsed = parseA1Cell(target.value.trim().toUpperCase());
      if (parsed) {
        this.#selected = { row: parsed.row, column: parsed.col };
        this.#updateSelection();
      } else {
        target.value = this.#selectedReference();
      }
      return;
    }
    if (target.dataset.role !== "file" || !target.files?.[0]) return;
    void this.openXLSX(target.files[0]);
    target.value = "";
  };

  #onFormulaChange = (event: Event): void => {
    const target = event.target;
    if (target instanceof HTMLInputElement) this.#writeCell(target.value);
  };

  #onCanvasPointerDown = (event: PointerEvent): void => {
    const cell = this.#cellAtPoint(event);
    if (!cell) return;
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    this.#selected = cell;
    this.#updateSelection();
    this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]')?.focus();
  };

  #onCanvasDoubleClick = (event: MouseEvent): void => {
    const cell = this.#cellAtPoint(event);
    if (!cell) return;
    this.#selected = cell;
    this.#updateSelection();
    this.#startCellEdit();
  };

  #selectSheet(index: number): void {
    if (!this.#workbook?.worksheets?.[index]) return;
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    this.#sheetIndex = index;
    this.#selected = { row: 1, column: 1 };
    this.#render();
  }

  #addSheet(): void {
    if (!this.#workbook) this.#workbook = { worksheets: [] };
    const worksheets = (this.#workbook.worksheets ??= []);
    const name = `Sheet${worksheets.length + 1}`;
    worksheets.push({ name, rows: [{ cells: [] }] });
    this.#sheetIndex = worksheets.length - 1;
    this.#selected = { row: 1, column: 1 };
    this.#render();
    this.#dispatch("docen:change");
  }

  #startCellEdit(): void {
    if (this.#activeEditor) return;
    const cell = this.#cellOf(this.activeSheet, this.#selected.row, this.#selected.column);
    const input = document.createElement("input");
    input.className = "editor";
    input.value = this.#entryOf(cell);
    input.dataset.reference = this.#selectedReference();
    const canvas = this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    if (!canvas) return;
    input.style.position = "absolute";
    const metrics = this.#metricsOf(this.activeSheet);
    input.style.left = `${metrics.columnX(this.#selected.column)}px`;
    input.style.top = `${metrics.rowY(this.#selected.row)}px`;
    input.style.width = `${metrics.columnWidth(this.#selected.column)}px`;
    input.style.height = `${metrics.rowHeight(this.#selected.row)}px`;
    canvas.append(input);
    this.#activeEditor = input;
    input.focus();
    input.select();
  }

  #commitCellEdit(input: HTMLInputElement): void {
    if (this.#activeEditor !== input) return;
    this.#writeCell(input.value);
  }

  #discardCellEdit(): void {
    this.#activeEditor?.remove();
    this.#activeEditor = null;
  }

  #writeCell(entry: string): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    const existing = this.#findCell(sheet, this.#selected.row, this.#selected.column);
    if (!existing && entry.trim() === "") {
      this.#discardCellEdit();
      this.#render();
      return;
    }
    const cell = existing ?? this.#cellAt(sheet, this.#selected.row, this.#selected.column);
    const before = structuredClone(cell);
    this.#applyEntry(cell, entry);
    const after = structuredClone(cell);
    if (JSON.stringify(before) === JSON.stringify(after)) {
      this.#discardCellEdit();
      this.#render();
      return;
    }
    this.#history.push({ cell, before, after });
    this.#redo = [];
    this.#discardCellEdit();
    this.#render();
    this.#dispatch("docen:change");
  }

  #undo(): void {
    const edit = this.#history.pop();
    if (!edit) return;
    this.#restoreCell(edit.cell, edit.before);
    this.#redo.push(edit);
    this.#render();
    this.#dispatch("docen:change");
  }

  #redoEdit(): void {
    const edit = this.#redo.pop();
    if (!edit) return;
    this.#restoreCell(edit.cell, edit.after);
    this.#history.push(edit);
    this.#render();
    this.#dispatch("docen:change");
  }

  #restoreCell(cell: CellOptions, snapshot: CellOptions): void {
    for (const key of Object.keys(cell) as (keyof CellOptions)[]) delete cell[key];
    Object.assign(cell, structuredClone(snapshot));
  }

  #clearHistory(): void {
    this.#history = [];
    this.#redo = [];
  }

  #moveSelection(rowDelta: number, columnDelta: number): void {
    this.#selected = {
      row: Math.max(1, this.#selected.row + rowDelta),
      column: Math.max(1, this.#selected.column + columnDelta),
    };
    this.#updateSelection();
  }

  #render(): void {
    const root = this.shadowRoot;
    if (!root) return;
    const sheet = this.activeSheet;
    const grid = root.querySelector<HTMLElement>('[data-role="grid"]');
    const tabs = root.querySelector<HTMLElement>('[data-role="sheets"]');
    if (!grid || !tabs) return;
    tabs.querySelectorAll("[data-sheet]").forEach((tab) => tab.remove());
    this.#renderGrid(sheet);
    for (const [index, item] of (this.#workbook?.worksheets ?? []).entries()) {
      const tab = document.createElement("button");
      tab.type = "button";
      tab.className = "sheet-tab";
      tab.dataset.sheet = String(index);
      tab.dataset.active = String(index === this.#sheetIndex);
      tab.textContent = item.name ?? `Sheet${index + 1}`;
      const addSheet = tabs.querySelector('[data-action="add-sheet"]');
      tabs.insertBefore(tab, addSheet);
    }
    const status = root.querySelector<HTMLElement>('[data-role="status"]');
    if (status)
      status.textContent = sheet
        ? `${sheet.name ?? "Sheet"} · ${this.#selectedReference()}`
        : "Open an XLSX workbook";
    this.#updateHistoryButtons();
    this.#updateFormulaBar();
  }

  #renderGrid(sheet: WorksheetOptions | null): void {
    const canvas = this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    if (!canvas) return;
    if (!sheet) {
      this.#app?.destroy();
      this.#app = null;
      canvas.replaceChildren();
      canvas.style.width = "100%";
      canvas.style.height = "100%";
      return;
    }
    if (!this.#leafer) {
      void this.#loadLeafer();
      return;
    }
    const bounds = this.#boundsOf(sheet);
    const metrics = this.#metricsOf(sheet);
    canvas.style.width = `${metrics.width}px`;
    canvas.style.height = `${metrics.height}px`;
    const { App, Rect, Text } = this.#leafer;
    this.#app ??= new App({
      view: canvas,
      fill: "#ffffff",
      tree: { type: "design" },
      move: { disabled: true },
      wheel: { disabled: true },
    });
    const tree = this.#app.tree;
    tree.clear();
    const width = metrics.width;
    const height = metrics.height;
    tree.add(new Rect({ width, height, fill: "#ffffff" }));
    for (let column = 0; column <= bounds.columns; column++) {
      const x = column === 0 ? 0 : metrics.columnX(column);
      const columnWidth = column === 0 ? ROW_HEADER_WIDTH : metrics.columnWidth(column);
      if (column > 0 && columnWidth === 0) continue;
      tree.add(
        new Rect({
          x,
          y: 0,
          width: columnWidth,
          height: metrics.headerHeight,
          fill: "#f4f6f8",
          stroke: "#d9dce1",
          strokeWidth: 1,
        }),
      );
      if (column > 0) {
        tree.add(
          new Text({
            x: x + 5,
            y: 5,
            text: columnToLetter(column),
            fill: "#5f6368",
            fontSize: 12,
            width: columnWidth - 10,
            align: "center",
            hittable: false,
          }),
        );
      }
    }
    for (let row = 1; row <= bounds.rows; row++) {
      const y = metrics.rowY(row);
      const rowHeight = metrics.rowHeight(row);
      if (rowHeight === 0) continue;
      tree.add(
        new Rect({
          x: 0,
          y,
          width: ROW_HEADER_WIDTH,
          height: rowHeight,
          fill: "#f4f6f8",
          stroke: "#d9dce1",
          strokeWidth: 1,
        }),
      );
      tree.add(
        new Text({
          x: 5,
          y: y + 5,
          text: String(row),
          fill: "#5f6368",
          fontSize: 12,
          width: ROW_HEADER_WIDTH - 10,
          align: "right",
          hittable: false,
        }),
      );
      for (let column = 1; column <= bounds.columns; column++) {
        const x = metrics.columnX(column);
        const columnWidth = metrics.columnWidth(column);
        if (columnWidth === 0) continue;
        const range = this.#mergeContaining(sheet, row, column);
        if (range && (range.startRow !== row || range.startColumn !== column)) continue;
        const cellWidth = range
          ? metrics.rangeWidth(range.startColumn, range.endColumn)
          : columnWidth;
        const cellHeight = range ? metrics.rangeHeight(range.startRow, range.endRow) : rowHeight;
        const cell = this.#cellOf(sheet, row, column);
        const selected =
          this.#mergeContains(range, this.#selected.row, this.#selected.column) ||
          (this.#selected.row === row && this.#selected.column === column);
        const style = this.#styleOf(cell);
        tree.add(
          new Rect({
            x,
            y,
            width: cellWidth,
            height: cellHeight,
            fill: selected ? "#eef6ff" : this.#fillOf(style),
            stroke: selected ? "#0f6cbd" : this.#borderColorOf(style),
            strokeWidth: selected ? 2 : 1,
          }),
        );
        const text = this.#displayOf(cell);
        if (text)
          tree.add(
            new Text({
              x: x + 7,
              y: y + 5,
              text,
              fill: cell.formula ? "#215e9b" : this.#textColorOf(style),
              fontSize: style?.font?.size ?? 13,
              fontFamily: style?.font?.font,
              fontWeight: style?.font?.bold ? "bold" : "normal",
              fontStyle: style?.font?.italic ? "italic" : "normal",
              textAlign:
                style?.alignment?.horizontal === "center"
                  ? "center"
                  : style?.alignment?.horizontal === "right"
                    ? "right"
                    : "left",
              width: cellWidth - 14,
              height: cellHeight - 8,
              overflow: "ellipsis",
              hittable: false,
            }),
          );
      }
    }
    this.#app.forceRender();
  }

  async #loadLeafer(): Promise<void> {
    if (this.#leafer || this.#leaferLoading || this.#canvasUnavailable) return;
    if (typeof window === "undefined" || typeof CanvasRenderingContext2D === "undefined") {
      this.#canvasUnavailable = true;
      return;
    }
    this.#leaferLoading = import("leafer-ui")
      .then((runtime) => {
        if (!this.isConnected) return;
        this.#leafer = runtime;
        this.#render();
      })
      .finally(() => {
        this.#leaferLoading = null;
      });
    await this.#leaferLoading;
  }

  #boundsOf(sheet: WorksheetOptions): { rows: number; columns: number } {
    let rows = Math.max(MIN_ROWS, sheet.rows?.length ?? 0);
    let columns = MIN_COLUMNS;
    for (const [rowIndex, row] of (sheet.rows ?? []).entries()) {
      rows = Math.max(rows, row.rowNumber ?? rowIndex + 1);
      for (const [cellIndex, cell] of (row.cells ?? []).entries()) {
        const position = cell.reference ? parseA1Cell(cell.reference) : undefined;
        columns = Math.max(columns, position?.col ?? cellIndex + 1);
      }
    }
    return { rows, columns };
  }

  #metricsOf(sheet: WorksheetOptions | null): {
    headerHeight: number;
    width: number;
    height: number;
    columnX: (column: number) => number;
    columnWidth: (column: number) => number;
    rowY: (row: number) => number;
    rowHeight: (row: number) => number;
    rangeWidth: (startColumn: number, endColumn: number) => number;
    rangeHeight: (startRow: number, endRow: number) => number;
  } {
    const bounds = sheet ? this.#boundsOf(sheet) : { rows: MIN_ROWS, columns: MIN_COLUMNS };
    const columnWidths = Array.from({ length: bounds.columns + 1 }, (_, column) =>
      column === 0 ? ROW_HEADER_WIDTH : this.#columnWidthOf(sheet, column),
    );
    const rowHeights = Array.from({ length: bounds.rows + 1 }, (_, row) =>
      row === 0 ? ROW_HEIGHT : this.#rowHeightOf(sheet, row),
    );
    const columnX = (column: number): number =>
      columnWidths.slice(0, column).reduce((total, width) => total + width, 0);
    const rowY = (row: number): number =>
      rowHeights.slice(0, row).reduce((total, height) => total + height, 0);
    const rangeWidth = (startColumn: number, endColumn: number): number =>
      columnWidths.slice(startColumn, endColumn + 1).reduce((total, width) => total + width, 0);
    const rangeHeight = (startRow: number, endRow: number): number =>
      rowHeights.slice(startRow, endRow + 1).reduce((total, height) => total + height, 0);
    return {
      headerHeight: ROW_HEIGHT,
      width: columnWidths.reduce((total, width) => total + width, 0),
      height: rowHeights.reduce((total, height) => total + height, 0),
      columnX,
      columnWidth: (column) => columnWidths[column] ?? COLUMN_WIDTH,
      rowY,
      rowHeight: (row) => rowHeights[row] ?? ROW_HEIGHT,
      rangeWidth,
      rangeHeight,
    };
  }

  #columnWidthOf(sheet: WorksheetOptions | null, column: number): number {
    const definition = sheet?.columns?.find((item) => column >= item.min && column <= item.max);
    if (definition?.hidden) return 0;
    if (definition?.width !== undefined) return Math.max(24, Math.round(definition.width * 8));
    return COLUMN_WIDTH;
  }

  #rowHeightOf(sheet: WorksheetOptions | null, rowNumber: number): number {
    const row = sheet?.rows?.find((item, index) => (item.rowNumber ?? index + 1) === rowNumber);
    if (row?.hidden) return 0;
    if (row?.height !== undefined) {
      if (typeof row.height === "number") return Math.max(12, Math.round((row.height * 96) / 72));
      const match = /^([0-9.]+)(pt|px)?$/.exec(row.height);
      if (match)
        return Math.max(12, Math.round(Number(match[1]) * (match[2] === "pt" ? 96 / 72 : 1)));
    }
    return ROW_HEIGHT;
  }

  #mergeContaining(sheet: WorksheetOptions, row: number, column: number): CellRange | undefined {
    for (const merge of sheet.mergeCells ?? []) {
      const range = this.#parseRange(merge.ref);
      if (
        range &&
        row >= range.startRow &&
        row <= range.endRow &&
        column >= range.startColumn &&
        column <= range.endColumn
      )
        return range;
    }
    return undefined;
  }

  #mergeContains(range: CellRange | undefined, row: number, column: number): boolean {
    return (
      range !== undefined &&
      row >= range.startRow &&
      row <= range.endRow &&
      column >= range.startColumn &&
      column <= range.endColumn
    );
  }

  #parseRange(value: string): CellRange | undefined {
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

  #styleOf(cell: CellOptions): CellStyle | undefined {
    if (cell.style && typeof cell.style === "object") return cell.style;
    if (typeof cell.style !== "number") return undefined;
    const xf = this.#workbook?.cellXfs?.[cell.style];
    if (!xf) return undefined;
    return {
      font: xf.fontId === undefined ? undefined : this.#workbook?.fonts?.[xf.fontId],
      fill: xf.fillId === undefined ? undefined : this.#workbook?.fills?.[xf.fillId],
      border: xf.borderId === undefined ? undefined : this.#workbook?.borders?.[xf.borderId],
      alignment: xf.alignment,
    };
  }

  #colorOf(color: CellColor | undefined, fallback: string): string {
    if (!color?.rgb) return fallback;
    return `#${color.rgb.length === 8 ? color.rgb.slice(2) : color.rgb}`;
  }

  #fillOf(style: CellStyle | undefined): string {
    const fill = style?.fill;
    return fill?.type === "solid" || fill?.patternType === "solid"
      ? this.#colorOf(fill.foregroundColor, "#ffffff")
      : "#ffffff";
  }

  #borderColorOf(style: CellStyle | undefined): string {
    return this.#colorOf(style?.border?.bottom?.color, "#e2e5e9");
  }

  #textColorOf(style: CellStyle | undefined): string {
    return this.#colorOf(style?.font?.color, "#242424");
  }

  #cellAt(sheet: WorksheetOptions | null, rowNumber: number, column: number): CellOptions {
    if (!sheet) return { reference: this.#referenceOf(rowNumber, column) };
    const rows = (sheet.rows ??= []);
    let row = rows.find((item, index) => (item.rowNumber ?? index + 1) === rowNumber);
    if (!row) {
      row = { rowNumber, cells: [] };
      rows.push(row);
    }
    const cells = (row.cells ??= []);
    const reference = this.#referenceOf(rowNumber, column);
    let cell = this.#findCell(sheet, rowNumber, column);
    if (!cell) {
      cell = { reference };
      cells.push(cell);
    }
    return cell;
  }

  #findCell(
    sheet: WorksheetOptions | null,
    rowNumber: number,
    column: number,
  ): CellOptions | undefined {
    const reference = this.#referenceOf(rowNumber, column);
    const row = sheet?.rows?.find((item, index) => (item.rowNumber ?? index + 1) === rowNumber);
    return row?.cells?.find(
      (item, index) => (item.reference ?? this.#referenceOf(rowNumber, index + 1)) === reference,
    );
  }

  #cellOf(sheet: WorksheetOptions | null, rowNumber: number, column: number): CellOptions {
    const cell = this.#findCell(sheet, rowNumber, column);
    return cell ?? { reference: this.#referenceOf(rowNumber, column) };
  }

  #cellAtPoint(event: MouseEvent): { row: number; column: number } | null {
    const canvas = this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    const sheet = this.activeSheet;
    if (!canvas || !sheet) return null;
    const rect = canvas.getBoundingClientRect();
    const x = event.clientX - rect.left;
    const y = event.clientY - rect.top;
    const metrics = this.#metricsOf(sheet);
    if (x < ROW_HEADER_WIDTH || y < metrics.headerHeight) return null;
    const row = this.#indexAtOffset(y, metrics.rowY, metrics.rowHeight, this.#boundsOf(sheet).rows);
    const column = this.#indexAtOffset(
      x,
      metrics.columnX,
      metrics.columnWidth,
      this.#boundsOf(sheet).columns,
    );
    const bounds = this.#boundsOf(sheet);
    return row !== undefined &&
      column !== undefined &&
      row >= 1 &&
      row <= bounds.rows &&
      column >= 1 &&
      column <= bounds.columns
      ? { row, column }
      : null;
  }

  #indexAtOffset(
    offset: number,
    start: (index: number) => number,
    size: (index: number) => number,
    max: number,
  ): number | undefined {
    for (let index = 1; index <= max; index++) {
      const begin = start(index);
      const end = begin + size(index);
      if (size(index) > 0 && offset >= begin && offset < end) return index;
    }
    return undefined;
  }

  #referenceOf(row: number, column: number): string {
    return `${columnToLetter(column)}${row}`;
  }

  #selectedReference(): string {
    return this.#referenceOf(this.#selected.row, this.#selected.column);
  }

  #entryOf(cell: CellOptions): string {
    if (typeof cell.formula === "string") return `=${cell.formula}`;
    if (cell.formula && typeof cell.formula === "object") return `=${cell.formula.formula}`;
    return this.#displayOf(cell);
  }

  #displayOf(cell: CellOptions): string {
    const value = cell.value;
    if (value === null || value === undefined) return "";
    if (value instanceof Date) return value.toISOString().slice(0, 10);
    if (typeof value === "object")
      return value.text ?? value.runs?.map((run) => run.text).join("") ?? "";
    return String(value);
  }

  #applyEntry(cell: CellOptions, entry: string): void {
    const reference = cell.reference ?? this.#selectedReference();
    const value = entry.trim();
    delete cell.formula;
    delete cell.value;
    delete cell.valueRaw;
    delete cell.inlineValueRaw;
    delete cell.cachedValueTypeRaw;
    delete cell.error;
    delete cell.typeRaw;
    delete cell.inline;
    delete cell.sharedIndex;
    if (value.startsWith("=")) {
      cell.reference = reference;
      cell.formula = value.slice(1);
      return;
    }
    if (value === "") {
      cell.reference = reference;
      return;
    }
    if (value === "TRUE") {
      cell.reference = reference;
      cell.value = true;
      return;
    }
    if (value === "FALSE") {
      cell.reference = reference;
      cell.value = false;
      return;
    }
    const number = Number(value);
    cell.reference = reference;
    cell.value = Number.isFinite(number) ? number : entry;
  }

  #dispatch(name: "docen:ready" | "docen:change"): void {
    this.dispatchEvent(
      new CustomEvent(name, {
        bubbles: true,
        composed: true,
        detail: name === "docen:change" ? { dirty: true } : undefined,
      }),
    );
  }

  #updateSelection(): void {
    const grid = this.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    if (grid && this.activeSheet) {
      const metrics = this.#metricsOf(this.activeSheet);
      grid.scrollTop = Math.max(0, metrics.rowY(this.#selected.row) - grid.clientHeight / 2);
      grid.scrollLeft = Math.max(0, metrics.columnX(this.#selected.column) - grid.clientWidth / 2);
      this.#renderGrid(this.activeSheet);
    }
    this.#updateFormulaBar();
    const status = this.shadowRoot?.querySelector<HTMLElement>('[data-role="status"]');
    if (status && this.activeSheet)
      status.textContent = `${this.activeSheet.name ?? "Sheet"} · ${this.#selectedReference()}`;
  }

  #updateFormulaBar(): void {
    const input = this.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    if (input)
      input.value =
        this.#workbook && this.activeSheet
          ? this.#entryOf(this.#cellOf(this.activeSheet, this.#selected.row, this.#selected.column))
          : "";
    const name = this.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    if (name) name.value = this.#selectedReference();
  }

  #updateHistoryButtons(): void {
    const undo = this.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="undo"]');
    const redo = this.shadowRoot?.querySelector<HTMLButtonElement>('[data-action="redo"]');
    if (undo) undo.disabled = this.#history.length === 0;
    if (redo) redo.disabled = this.#redo.length === 0;
  }
}

export default DocenWorkbook;
