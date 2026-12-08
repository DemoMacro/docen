import { ptToPx } from "@docen/layout";
import { attr, css, customElement, html } from "@microsoft/fast-element";
import {
  FormulaParseError,
  formulaFunctions,
  shiftFormula as shiftOfficeFormula,
} from "@office-open/formula";
import {
  columnToLetter,
  generateWorkbook,
  parseA1Cell,
  parseWorkbook,
  Styles,
  type CellOptions,
  type CommentOptions,
  type ColumnOptions,
  type AutoFilterOptions,
  type FilterColumnOptions,
  type PictureOptions,
  type RowOptions,
  type SheetViewOptions,
  type TableOptions,
  type WorkbookOptions,
  type WorksheetOptions,
} from "@office-open/xlsx";
import { calculateWorkbookFormulas } from "office-open/formula";

import { stepFontSize } from "./font-size";
import { wordWildcardToRegExp } from "./search/wildcard";
import "./ui/components/workspace/workspace";
import "./ui/components/workspace/title-bar";
import "./ui/components/workspace/document-area";
import "./ui/components/workspace/command-search";
import "./ui/components/workspace/find-replace-dialog";
import "./ui/components/workspace/formula-dialog";
import "./ui/components/workspace/link-dialog";
import "./ui/components/workspace/task-pane";
import "./ui/components/workspace/comments-pane";
import "./ui/components/workspace/status-bar";
import "./ui/components/ribbon/ribbon";
import "./ui/components/ribbon/ribbon-panel";
import { AddinHost } from "./ui/addin/host";
import type { ColorValue } from "./ui/components/ribbon/color-picker";
import { ribbonLayoutStyles } from "./ui/components/ribbon/layout-styles";
import { syncCommandSearchAvailability } from "./ui/components/workspace/command-search";
import "./ui/components/context-menu";
import type { CommentCard } from "./ui/components/workspace/comments-pane";
import type { LinkValues } from "./ui/components/workspace/link-dialog";
import { notifyLocaleChange, observeLang } from "./ui/i18n";
import { registerComponents } from "./ui/registry";
import {
  createAxisMetrics,
  frozenPaneOf,
  indexAtOffset,
  MAX_COLUMNS,
  MAX_ROWS,
  SHEET_BOUNDS,
  type AxisOverride,
} from "./workbook/axis";
import { storeAxisStyles, styledColumns, styledRows } from "./workbook/axis-style";
import {
  BORDER_SIDES,
  borderKey,
  cellEntry,
  cellTextAlign,
  displayCell,
  fillColorOf,
  richTextOf,
  type BorderSide,
  type CellColor,
  type CellStyle,
} from "./workbook/cell";
import { CellInput, type CellField } from "./workbook/cell-input";
import { moveFormulaReferences, type CutArea } from "./workbook/cut-formula";
import { canInsertFormulaReference } from "./workbook/formula-reference";
import { paintWorksheetGrid } from "./workbook/grid-paint";
import { workbookText } from "./workbook/i18n";
import { builtInNumberFormat } from "./workbook/number-format";
import { containsCell, parseCellRange, subtractRange, type CellRange } from "./workbook/range";
import { workbookRibbonTabs } from "./workbook/ribbon";
import { richTextLinesOf } from "./workbook/rich-text";
import { orderWorksheetRows } from "./workbook/rows";
import { readSheetSelection, writeSheetSelection, type SheetSelection } from "./workbook/selection";
import { prepareSheetInsertion, updateSheetIndices } from "./workbook/sheet-insertion";
import {
  transformWorkbookReferences,
  transformWorksheetOptions,
  type StructureChange,
  type WorksheetAxis,
} from "./workbook/structure";
import { WorksheetSurface, type WorksheetMetrics } from "./workbook/surface";

type BorderPreset = BorderSide | "all" | "none" | "outside";

type WorkbookInput = Uint8Array | ArrayBuffer | Blob;

const PICTURE_TYPES = new Map<string, PictureOptions["type"]>([
  ["image/png", "png"],
  ["image/jpeg", "jpg"],
  ["image/gif", "gif"],
  ["image/webp", "webp"],
]);

const FORMULA_FUNCTION_NAMES = new Set(formulaFunctions.map((entry) => entry.name));

function readFileAsDataURL(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === "string") resolve(reader.result);
      else reject(new Error("Unable to read the selected picture"));
    };
    reader.onerror = () => reject(reader.error ?? new Error("Unable to read the selected picture"));
    reader.readAsDataURL(file);
  });
}

type TextToColumnsDelimiter = "comma" | "tab" | "semicolon" | "space";

function splitTextColumn(value: string, delimiter: TextToColumnsDelimiter): string[] {
  if (delimiter === "space") return value.trim() === "" ? [""] : value.trim().split(/\s+/);
  const separator = delimiter === "comma" ? "," : delimiter === "tab" ? "\t" : ";";
  const fields = [""];
  let quoted = false;
  for (let index = 0; index < value.length; index += 1) {
    const character = value[index]!;
    if (character === '"') {
      if (quoted && value[index + 1] === '"') {
        fields[fields.length - 1] += '"';
        index += 1;
      } else quoted = !quoted;
    } else if (character === separator && !quoted) fields.push("");
    else fields[fields.length - 1] += character;
  }
  return fields;
}

function parseClipboardTsv(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let quoted = false;
  const normalized = text.replace(/\r\n?/g, "\n");
  for (let index = 0; index < normalized.length; index += 1) {
    const character = normalized[index]!;
    if (character === '"' && (quoted || field.length === 0)) {
      if (quoted && normalized[index + 1] === '"') {
        field += '"';
        index += 1;
      } else quoted = !quoted;
    } else if (character === "\t" && !quoted) {
      row.push(field);
      field = "";
    } else if (character === "\n" && !quoted) {
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
    } else field += character;
  }
  if (field !== "" || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

function textSeriesOf(values: readonly unknown[]): TextSeries | undefined {
  const strings = values.filter((value): value is string => typeof value === "string");
  if (strings.length !== values.length || strings.length < 2) return undefined;
  const parts = strings.map((value) => /^(.*?)(-?\d+)(\D*)$/.exec(value));
  const first = parts[0];
  const previous = parts.at(-2);
  const last = parts.at(-1);
  if (!first || !previous || !last) return undefined;
  const prefix = first[1]!;
  const suffix = first[3]!;
  if (parts.some((part) => !part || part[1] !== prefix || part[3] !== suffix)) return undefined;
  const numbers = parts.map((part) => Number(part![2]));
  const width = parts.reduce(
    (maximum, part) => Math.max(maximum, part![2]!.replace(/^-/, "").length),
    0,
  );
  return {
    prefix,
    suffix,
    first: numbers[0]!,
    last: numbers.at(-1)!,
    step: numbers.at(-1)! - numbers.at(-2)!,
    width,
  };
}

function textSeriesValue(series: TextSeries, value: number): string {
  const sign = value < 0 ? "-" : "";
  const digits = String(Math.abs(value)).padStart(series.width, "0");
  return `${series.prefix}${sign}${digits}${series.suffix}`;
}

const ROW_HEIGHT = 20;
const COLUMN_WIDTH = 64;
const ROW_HEADER_WIDTH = 42;
const MAX_FILL_CELLS = 100_000;
const RESIZE_HANDLE_SIZE = 5;
const MIN_COLUMN_SIZE = 24;
const MAX_COLUMN_SIZE = 1_800;
const MIN_ROW_SIZE = 12;
const MAX_ROW_SIZE = 545;

interface CellEdit {
  kind: "cell";
  sheet: WorksheetOptions;
  row: RowOptions;
  cell: CellOptions;
  before: CellOptions | null;
  after: CellOptions;
  rowCreated: boolean;
  cellCreated: boolean;
  rowsPresent: boolean;
  cellsPresent: boolean;
}

interface CellChangeEntry {
  sheet: WorksheetOptions;
  row: RowOptions;
  cell: CellOptions;
  before: CellOptions | null;
  after: CellOptions;
  rowCreated: boolean;
  cellCreated: boolean;
  rowsPresent: boolean;
  cellsPresent: boolean;
}

interface CellChangesEdit {
  kind: "cells";
  entries: CellChangeEntry[];
  names?: { index: number; before: string; after: string }[];
  selection?: { sheet: WorksheetOptions; before: SheetSelection; after: SheetSelection };
}

interface WorksheetEdit {
  kind: "worksheet";
  restoreScroll?: boolean;
  sheet: WorksheetOptions;
  before: WorksheetOptions;
  after: WorksheetOptions;
  previousSelected: { row: number; column: number };
  nextSelected: { row: number; column: number };
}

interface StructureEdit {
  kind: "structure";
  before: StructureSnapshot;
  after: StructureSnapshot;
  previousSelected: { row: number; column: number };
  nextSelected: { row: number; column: number };
}

interface StructureSnapshot {
  value: Omit<WorkbookOptions, "worksheets">;
  worksheetsPresent: boolean;
  worksheets: Array<{
    target: WorksheetOptions;
    value: Omit<WorksheetOptions, "rows">;
    rowsPresent: boolean;
    rows: Array<{
      target: RowOptions;
      value: Omit<RowOptions, "cells">;
      cellsPresent: boolean;
      cells: Array<{ target: CellOptions; value: CellOptions }>;
    }>;
  }>;
}

interface WorkbookClipboardCell {
  rowOffset: number;
  columnOffset: number;
  sourceRow: number;
  sourceColumn: number;
  cell: CellOptions;
}

interface WorkbookClipboard {
  range: CellRange;
  cells: WorkbookClipboardCell[];
  source: "cells" | "text";
  cut?: { sheet: WorksheetOptions; areas: CutArea[] };
}

interface AxisResize {
  axis: "column" | "row";
  index: number;
  origin: number;
  size: number;
  before: WorksheetOptions;
}

interface FillDrag {
  range: CellRange;
  target: { row: number; column: number } | null;
}

interface TextSeries {
  prefix: string;
  suffix: string;
  first: number;
  last: number;
  step: number;
  width: number;
}

interface SheetEdit {
  kind: "sheet";
  workbook: WorkbookOptions;
  previousWorkbook: WorkbookOptions | null;
  worksheetsPresent: boolean;
  sheet: WorksheetOptions;
  index: number;
  tab: number;
  previousSheetIndex: number;
}

type WorkbookEdit = CellEdit | CellChangesEdit | SheetEdit | WorksheetEdit | StructureEdit;

function shiftFormula(
  formula: NonNullable<CellOptions["formula"]>,
  rowDelta: number,
  columnDelta: number,
): NonNullable<CellOptions["formula"]> {
  if (typeof formula === "string")
    return shiftOfficeFormula(formula, { rows: rowDelta, columns: columnDelta });
  return {
    ...formula,
    formula: shiftOfficeFormula(formula.formula, { rows: rowDelta, columns: columnDelta }),
  };
}

function sharedFormulaMasters(rows: ReadonlyMap<number, RowOptions>) {
  const masters = new Map<number, { row: number; column: number; formula: string }>();
  for (const [row, options] of rows) {
    for (const [index, cell] of (options.cells ?? []).entries()) {
      const formula = cell.formula;
      if (
        typeof formula !== "object" ||
        formula.type !== "shared" ||
        formula.sharedIndex === undefined ||
        !formula.formula
      )
        continue;
      const column = cell.reference ? parseA1Cell(cell.reference)?.col : index + 1;
      if (column !== undefined)
        masters.set(formula.sharedIndex, { row, column, formula: formula.formula });
    }
  }
  return masters;
}

interface SortableDrawingAnchor {
  anchorType?: string;
  col: number;
  row: number;
  toCol?: number;
  toRow?: number;
}

function remapDrawingRows<T extends SortableDrawingAnchor>(
  drawings: T[] | undefined,
  range: CellRange,
  targetRows: ReadonlyMap<number, number>,
): void {
  for (const drawing of drawings ?? []) {
    if (
      drawing.anchorType === "absolute" ||
      drawing.row < range.startRow ||
      drawing.row > range.endRow ||
      drawing.col < range.startColumn ||
      drawing.col > range.endColumn
    )
      continue;
    const targetRow = targetRows.get(drawing.row);
    if (targetRow === undefined) continue;
    const rowDelta = targetRow - drawing.row;
    drawing.row = targetRow;
    if (drawing.toRow !== undefined) drawing.toRow += rowDelta;
  }
}

interface FormulaCacheSnapshot {
  cell: CellOptions;
  key: string;
  value: CellOptions["value"];
  error?: string;
}

type ThemeColorScheme = NonNullable<NonNullable<WorkbookOptions["theme"]>["colorScheme"]>;

const EXCEL_THEME_SLOTS: readonly (keyof ThemeColorScheme)[] = [
  "light1",
  "dark1",
  "light2",
  "dark2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hyperlink",
  "followedHyperlink",
];

const DEFAULT_INDEXED_COLORS = [
  "000000",
  "FFFFFF",
  "FF0000",
  "00FF00",
  "0000FF",
  "FFFF00",
  "FF00FF",
  "00FFFF",
  "000000",
  "FFFFFF",
  "800000",
  "008000",
  "000080",
  "808000",
  "800080",
  "008080",
  "C0C0C0",
  "808080",
  "9999FF",
  "993366",
  "FFFFCC",
  "CCFFFF",
  "660066",
  "FF8080",
  "0066CC",
  "CCCCFF",
  "000080",
  "FF00FF",
  "FFFF00",
  "00FFFF",
  "800080",
  "800000",
  "008080",
  "0000FF",
  "00CCFF",
  "CCFFFF",
  "CCFFCC",
  "FFFF99",
  "99CCFF",
  "FF99CC",
  "CC99FF",
  "FFCC99",
  "3366FF",
  "33CCCC",
  "99CC00",
  "FFCC00",
  "FF9900",
  "FF6600",
  "666699",
  "969696",
  "003366",
  "339966",
  "003300",
  "333300",
  "993300",
  "993366",
  "333399",
  "333333",
] as const;

interface PointerPosition {
  clientX: number;
  clientY: number;
}

interface RememberedSheetSelection {
  selection: SheetSelection;
  initial: string;
  edited?: { activeCell: string; sqref: string };
}

interface FormulaReference {
  readonly field: CellField;
  readonly start: number;
  anchor: { row: number; column: number };
  focus: { row: number; column: number };
  pointerId?: number;
  sheetIndex?: number;
  end: number;
  value: string;
  range?: CellRange;
}

interface WorkbookFindRequest {
  action: "find-next" | "replace-next" | "replace-all";
  find: string;
  replace: string;
  caseSensitive: boolean;
  wholeWord: boolean;
  wildcard: boolean;
}

interface WorkbookMatch {
  row: number;
  column: number;
  cell: CellOptions;
  rowOptions: RowOptions;
  value: string;
}

interface WorkbookCommentEvent {
  id?: number;
  text?: string;
}

function filterRangeOf(filter: string | AutoFilterOptions | undefined): CellRange | undefined {
  return typeof filter === "string"
    ? parseRangeReference(filter)
    : filter
      ? parseRangeReference(filter.ref)
      : undefined;
}

function parseRangeReference(reference: string): CellRange | undefined {
  const [start, end = start] = reference.split(":");
  const first = start ? parseA1Cell(start) : undefined;
  const last = end ? parseA1Cell(end) : undefined;
  if (!first || !last) return undefined;
  return {
    startRow: Math.min(first.row, last.row),
    endRow: Math.max(first.row, last.row),
    startColumn: Math.min(first.col, last.col),
    endColumn: Math.max(first.col, last.col),
  };
}

const styles = css`
  ${ribbonLayoutStyles}
  :host {
    display: block;
    height: 100%;
    min-width: 0;
    min-height: 0;
  }
  docen-workspace {
    flex: 1 1 auto;
    height: 100%;
    min-width: 0;
    min-height: 0;
  }
  docen-title-bar {
    --workbook-header-gap: 6px;
  }
  .header-controls {
    display: flex;
    align-items: center;
    gap: var(--workbook-header-gap);
    min-width: 0;
  }
  .filename {
    max-width: 32vw;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
    color: var(--docen-color-text-muted, #6b6b6b);
  }
  .formula-bar {
    display: flex;
    flex: 0 0 auto;
    align-items: center;
    gap: 8px;
    min-height: 38px;
    padding: 4px 8px;
    box-sizing: border-box;
    border-bottom: 1px solid #d9dce1;
    background: var(--docen-color-bg, #fff);
  }
  .formula-bar[data-expanded="true"] {
    align-items: flex-start;
  }
  docen-document-area {
    --docen-page-gap: 0px;
  }
  .surface {
    display: flex;
    width: 100%;
    height: 100%;
    min-height: 0;
    min-width: 0;
    flex-direction: column;
    overflow: hidden;
  }
  button,
  input,
  textarea {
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
    box-sizing: border-box;
    height: 28px;
    padding: 5px 8px;
    border: 1px solid #d5d8dd;
    border-radius: 4px;
    resize: none;
    font: inherit;
    line-height: 1.25;
  }
  .formula-bar[data-expanded="true"] .formula {
    height: 112px;
    resize: vertical;
  }
  .grid-wrap {
    flex: 1 1 auto;
    min-height: 0;
    min-width: 0;
    overflow: auto;
    background: #fff;
  }
  docen-context-menu {
    display: flex;
    flex: 1 1 auto;
    min-width: 0;
    min-height: 0;
  }
  .canvas-surface {
    position: relative;
    flex: 0 0 auto;
    min-width: 0;
    min-height: 0;
    outline: none;
  }
  .canvas-viewport {
    position: sticky;
    top: 0;
    left: 0;
    overflow: hidden;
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
  .editor {
    position: absolute;
    box-sizing: border-box;
    padding: 0 7px;
    border: 0;
    outline: 2px solid #0f6cbd;
    background: #fff;
    color: inherit;
    font: inherit;
    z-index: 2;
    resize: none;
    white-space: pre-wrap;
  }
`;

const template = html<DocenWorkbook>`
  <docen-workspace>
    <docen-title-bar slot="header" part="header">
      <div slot="start" class="header-controls">
        <strong>Excel</strong>
        <docen-ribbon-button
          data-action="open"
          icon="open"
          label="Open"
          icon-only
        ></docen-ribbon-button>
        <docen-ribbon-button
          data-action="save"
          icon="save"
          label="Save"
          icon-only
        ></docen-ribbon-button>
        <docen-ribbon-button
          data-action="undo"
          icon="undo"
          label="Undo"
          icon-only
          disabled
        ></docen-ribbon-button>
        <docen-ribbon-button
          data-action="redo"
          icon="redo"
          label="Redo"
          icon-only
          disabled
        ></docen-ribbon-button>
        <span class="filename">Workbook</span>
      </div>
      <docen-command-search slot="search"></docen-command-search>
    </docen-title-bar>
    <docen-ribbon slot="ribbon" part="ribbon">
      <docen-ribbon-panel value="home" data-active></docen-ribbon-panel>
    </docen-ribbon>
    <docen-document-area>
      <div class="surface">
        <div class="formula-bar" data-role="formula-panel">
          <input class="name-box" data-role="name" aria-label="Cell reference" value="A1" />
          <button type="button" data-action="insert-function" aria-label="Insert function">
            ƒx
          </button>
          <textarea
            class="formula"
            data-role="formula"
            aria-label="Formula bar"
            placeholder="Enter value or formula"
            rows="1"
          ></textarea>
          <button
            type="button"
            data-action="toggle-formula-bar"
            aria-label="Expand formula bar"
            aria-expanded="false"
          >
            v
          </button>
        </div>
        <div class="grid-wrap" data-role="grid">
          <docen-context-menu part="context-menu">
            <div class="canvas-surface" data-role="canvas" tabindex="0" aria-label="Worksheet">
              <div class="canvas-viewport" data-role="canvas-viewport"></div>
            </div>
          </docen-context-menu>
        </div>
        <div class="sheets" data-role="sheets">
          <button type="button" data-action="add-sheet" aria-label="Add worksheet">+</button>
        </div>
      </div>
    </docen-document-area>
    <docen-task-pane slot="task-pane-end" position="end" title="Comments" data-role="comments-pane">
      <docen-comments-pane simple compose-label="New comment"></docen-comments-pane>
    </docen-task-pane>
    <docen-status-bar
      slot="status"
      part="status"
      message="Open an XLSX workbook"
      zoom="100"
    ></docen-status-bar>
  </docen-workspace>
  <input data-role="file" type="file" accept=".xlsx" hidden />
  <input
    data-role="image-file"
    type="file"
    accept="image/png,image/jpeg,image/gif,image/webp"
    hidden
  />
`;

/** `<docen-workbook>` — a workbook editor backed by `WorkbookOptions`. */
@customElement({ name: "docen-workbook", template, styles })
class DocenWorkbook extends AddinHost {
  @attr filename?: string;

  #workbook: WorkbookOptions | null = null;
  #sheetIndex = 0;
  #selected = { row: 1, column: 1 };
  #selectionEnd = { row: 1, column: 1 };
  #selectionOverride: CellRange | null = null;
  #additionalSelections: CellRange[] = [];
  #sheetSelections = new WeakMap<WorksheetOptions, RememberedSheetSelection>();
  #initialSelection = "";
  #lastSelectAllRange: CellRange | null = null;
  #borderPreset: BorderPreset = "bottom";
  #draggingSelection = false;
  #modifiedSelection: {
    anchor: CellRange;
    active: { row: number; column: number };
    ranges: CellRange[];
    subtract: boolean;
  } | null = null;
  #headerSelection: {
    kind: "row" | "column";
  } | null = null;
  #headerAnchor: { kind: "row" | "column"; index: number } | null = null;
  #contextAxis: "row" | "column" | null = null;
  #selectionPointer: PointerPosition | null = null;
  #selectionScrollFrame: number | null = null;
  #openGeneration = 0;
  #history: WorkbookEdit[] = [];
  #redo: WorkbookEdit[] = [];
  #surface?: WorksheetSurface;
  #restoreSheetScroll = true;
  #cellInput: CellInput | undefined;
  #formulaReference?: FormulaReference;
  #formulaPointMode = true;
  #formulaOrigin?: number;

  get #activeEditor(): CellField | undefined {
    return this.#cellInput?.field;
  }
  #unobserveLang: (() => void) | null = null;
  #langObserver?: MutationObserver;
  #clipboard: WorkbookClipboard | null = null;
  #endMode = false;
  #axisResize: AxisResize | null = null;
  #fillDrag: FillDrag | null = null;
  #gridlines = true;
  #headings = true;
  #zoom = 100;

  connectedCallback(): void {
    super.connectedCallback();
    this.#langObserver = new MutationObserver(() => {
      this.#syncLang();
      notifyLocaleChange();
    });
    this.#langObserver.observe(this, { attributes: true, attributeFilter: ["lang"] });
    this.#unobserveLang = observeLang(() => this.#renderChrome());
    this.#syncLang();
    if (this.lang) this.#renderChrome();
    this.shadowRoot?.addEventListener("click", this.#onClick);
    this.shadowRoot?.addEventListener("pointerdown", this.#onSheetPointerDown);
    this.shadowRoot?.addEventListener("command", this.#onCommand);
    this.shadowRoot?.addEventListener("keydown", this.#onKeyDown);
    this.shadowRoot?.addEventListener("change", this.#onChange);
    this.shadowRoot?.addEventListener("contextmenu", this.#onContextMenu, true);
    this.shadowRoot?.addEventListener("find-replace:action", this.#onFindReplace);
    this.shadowRoot?.addEventListener("formula:insert", this.#onFormulaInsert);
    this.shadowRoot?.addEventListener("link:ok", this.#onLinkOk);
    this.shadowRoot?.addEventListener("comment:create", this.#onCommentCreate);
    this.shadowRoot?.addEventListener("comment:select", this.#onCommentSelect);
    this.shadowRoot?.addEventListener("comment:update", this.#onCommentUpdate);
    this.shadowRoot?.addEventListener("comment:delete", this.#onCommentDelete);
    const grid = this.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    const canvas = grid?.querySelector<HTMLElement>('[data-role="canvas"]');
    const view = canvas?.querySelector<HTMLElement>('[data-role="canvas-viewport"]');
    canvas?.addEventListener("focusout", this.#clearEndMode);
    if (grid && canvas && view) {
      this.#restoreSheetScroll = true;
      this.#surface = new WorksheetSurface(
        grid,
        canvas,
        view,
        () => this.#renderGrid(this.activeSheet),
        (error) => this.#showError(error),
      );
    }
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.addEventListener("pointerdown", this.#onCanvasPointerDown);
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.addEventListener("pointermove", this.#onCanvasPointerMove);
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.addEventListener("pointerup", this.#onCanvasPointerUp);
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.addEventListener("pointercancel", this.#onCanvasPointerUp);
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.addEventListener("dblclick", this.#onCanvasDoubleClick);
    const formula = this.#formulaField();
    formula?.addEventListener("change", this.#onFormulaChange);
    formula?.addEventListener("blur", this.#onFormulaChange);
    formula?.addEventListener("focus", this.#onFormulaFocus);
    formula?.addEventListener("input", this.#clearFormulaReference);
    formula?.addEventListener("keydown", this.#onFormulaKeyDown);
    this.shadowRoot
      ?.querySelector<HTMLElement>("docen-status-bar")
      ?.addEventListener("zoom:change", this.#onZoomChange);
    this.#render();
    if (typeof HTMLElement.prototype.attachInternals === "function")
      void registerComponents().then(() => {
        if (this.isConnected) this.#renderChrome();
      });
  }

  filenameChanged(): void {
    this.#syncFilename();
  }

  protected addinsChanged(): void {
    this.#renderChrome();
  }

  disconnectedCallback(): void {
    this.#langObserver?.disconnect();
    this.#langObserver = undefined;
    this.#unobserveLang?.();
    this.#unobserveLang = null;
    this.shadowRoot?.removeEventListener("click", this.#onClick);
    this.shadowRoot?.removeEventListener("pointerdown", this.#onSheetPointerDown);
    this.shadowRoot?.removeEventListener("command", this.#onCommand);
    this.shadowRoot?.removeEventListener("keydown", this.#onKeyDown);
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.removeEventListener("focusout", this.#clearEndMode);
    this.#endMode = false;
    this.shadowRoot?.removeEventListener("change", this.#onChange);
    this.shadowRoot?.removeEventListener("contextmenu", this.#onContextMenu, true);
    this.shadowRoot?.removeEventListener("find-replace:action", this.#onFindReplace);
    this.shadowRoot?.removeEventListener("formula:insert", this.#onFormulaInsert);
    this.shadowRoot?.removeEventListener("link:ok", this.#onLinkOk);
    this.shadowRoot?.removeEventListener("comment:create", this.#onCommentCreate);
    this.shadowRoot?.removeEventListener("comment:select", this.#onCommentSelect);
    this.shadowRoot?.removeEventListener("comment:update", this.#onCommentUpdate);
    this.shadowRoot?.removeEventListener("comment:delete", this.#onCommentDelete);
    this.#surface?.destroy();
    this.#surface = undefined;
    if (this.#selectionScrollFrame !== null && typeof cancelAnimationFrame === "function")
      cancelAnimationFrame(this.#selectionScrollFrame);
    this.#selectionScrollFrame = null;
    this.#selectionPointer = null;
    this.#draggingSelection = false;
    this.#modifiedSelection = null;
    this.#headerSelection = null;
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.removeEventListener("pointerdown", this.#onCanvasPointerDown);
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.removeEventListener("pointermove", this.#onCanvasPointerMove);
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.removeEventListener("pointerup", this.#onCanvasPointerUp);
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.removeEventListener("pointercancel", this.#onCanvasPointerUp);
    this.shadowRoot
      ?.querySelector<HTMLElement>('[data-role="canvas"]')
      ?.removeEventListener("dblclick", this.#onCanvasDoubleClick);
    const formula = this.#formulaField();
    formula?.removeEventListener("change", this.#onFormulaChange);
    formula?.removeEventListener("blur", this.#onFormulaChange);
    formula?.removeEventListener("focus", this.#onFormulaFocus);
    formula?.removeEventListener("input", this.#clearFormulaReference);
    formula?.removeEventListener("keydown", this.#onFormulaKeyDown);
    this.shadowRoot
      ?.querySelector<HTMLElement>("docen-status-bar")
      ?.removeEventListener("zoom:change", this.#onZoomChange);
    this.#discardCellEdit();
    this.#formulaOrigin = undefined;
    super.disconnectedCallback();
  }

  #syncLang(): void {
    const workspace = this.shadowRoot?.querySelector("docen-workspace");
    if (this.lang) workspace?.setAttribute("lang", this.lang);
    else workspace?.removeAttribute("lang");
  }

  #renderChrome(): void {
    const root = this.shadowRoot;
    const titleBar = root?.querySelector("docen-title-bar");
    if (!root || !titleBar) return;
    const workspace = root.querySelector("docen-workspace") ?? document.documentElement;
    this.#syncFilename();
    for (const [action, label] of Object.entries({
      open: "Open",
      save: "Save",
      undo: "Undo",
      redo: "Redo",
    })) {
      titleBar
        .querySelector(`[data-action="${action}"]`)
        ?.setAttribute("label", workbookText(label, workspace));
    }
    root
      .querySelector('[data-role="name"]')
      ?.setAttribute("aria-label", workbookText("Name Box", workspace));
    const formula = root.querySelector('[data-role="formula"]');
    formula?.setAttribute("aria-label", workbookText("Formula bar", workspace));
    formula?.setAttribute("placeholder", workbookText("Enter value or formula", workspace));
    if (!this.activeSheet || this.#endMode) this.#updateSelectionStatus();
    const toggle = root.querySelector('[data-action="toggle-formula-bar"]');
    toggle?.setAttribute(
      "aria-label",
      workbookText(
        toggle.getAttribute("aria-expanded") === "true"
          ? "Collapse formula bar"
          : "Expand formula bar",
        workspace,
      ),
    );
    const insertLabel = workbookText("Insert function", workspace);
    const insertFunction = root.querySelector('[data-action="insert-function"]');
    insertFunction?.setAttribute("aria-label", insertLabel);
    insertFunction?.setAttribute("title", insertLabel);
    root
      .querySelector('[data-role="canvas"]')
      ?.setAttribute("aria-label", workbookText("Worksheet", workspace));
    root
      .querySelector('[data-action="add-sheet"]')
      ?.setAttribute("aria-label", workbookText("Add worksheet", workspace));
    root
      .querySelector('[data-role="comments-pane"]')
      ?.setAttribute("title", workbookText("Comments", workspace));
    root
      .querySelector("docen-comments-pane")
      ?.setAttribute("compose-label", workbookText("New comment", workspace));
    this.renderRibbon(workbookRibbonTabs());
    this.#syncRibbonState();
    this.#updateHistoryButtons();
  }

  #syncFilename(): void {
    const label = this.shadowRoot?.querySelector(".filename");
    if (label) label.textContent = this.filename || workbookText("Workbook", label);
  }

  get workbook(): WorkbookOptions | null {
    return this.#workbook;
  }

  get activeSheet(): WorksheetOptions | null {
    return this.#workbook?.worksheets?.[this.#sheetIndex] ?? null;
  }

  getContent(): WorkbookOptions | null {
    this.#saveSheetScroll();
    return this.#workbook ? structuredClone(this.#workbook) : null;
  }

  setContent(content: WorkbookOptions): void {
    this.#openGeneration++;
    this.#formulaOrigin = undefined;
    this.#discardCellEdit();
    this.#workbook = structuredClone(content);
    const activeTab = content.bookView && content.bookView.activeTab;
    const definition =
      typeof activeTab === "number" ? content.sheetDefinitions?.[activeTab] : undefined;
    const index = definition
      ? content.worksheets?.findIndex((sheet) => sheet.name === definition.name)
      : activeTab;
    const sheet = typeof index === "number" ? content.worksheets?.[index] : undefined;
    this.#sheetIndex =
      typeof index === "number" && sheet && (!sheet.state || sheet.state === "visible")
        ? index
        : (this.#firstVisibleSheetIndex(content) ?? 0);
    this.#sheetSelections = new WeakMap();
    this.#restoreSheetSelection();
    this.#clipboard = null;
    this.#endMode = false;
    this.#axisResize = null;
    this.#draggingSelection = false;
    this.#modifiedSelection = null;
    this.#headerSelection = null;
    this.#headerAnchor = null;
    this.#selectionPointer = null;
    this.#syncViewFromSheet();
    this.#clearHistory();
    this.#render();
    this.#dispatch("docen:ready");
  }

  async openXLSX(input: WorkbookInput): Promise<void> {
    const generation = ++this.#openGeneration;
    const data =
      input instanceof Blob
        ? new Uint8Array(await input.arrayBuffer())
        : input instanceof ArrayBuffer
          ? new Uint8Array(input)
          : input;
    const workbook = await parseWorkbook(data);
    if (generation !== this.#openGeneration) return;
    this.setContent(workbook);
  }

  async saveXLSX(): Promise<Uint8Array> {
    if (!this.#workbook) throw new Error("No workbook is open");
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    this.#commitFocusedFormula();
    this.#saveSheetScroll();
    this.#rememberSheetSelection();
    const workbook = { ...this.#workbook };
    if (workbook.worksheets) {
      workbook.worksheets = workbook.worksheets.map((sheet) => {
        const remembered = this.#sheetSelections.get(sheet);
        const ordered = orderWorksheetRows(sheet);
        if (!remembered?.edited) return ordered;
        return writeSheetSelection(
          ordered,
          remembered.selection.selected,
          remembered.edited.activeCell,
          remembered.edited.sqref,
        );
      });
    }
    const tabIndex =
      workbook.sheetDefinitions?.findIndex((sheet) => sheet.name === this.activeSheet?.name) ?? -1;
    const activeTab = tabIndex >= 0 ? tabIndex : this.#sheetIndex;
    if (workbook.bookView === false || activeTab === (workbook.bookView?.activeTab ?? 0))
      return generateWorkbook(workbook);
    return generateWorkbook({ ...workbook, bookView: { ...workbook.bookView, activeTab } });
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

  setZoom(value: number): void {
    this.#setZoom(value);
  }

  getZoom(): number {
    return this.#zoom;
  }

  #onClick = (event: Event): void => {
    const target = event.target;
    if (!(target instanceof HTMLElement)) return;
    if (target.dataset.sheet) {
      const index = Number(target.dataset.sheet);
      if (!this.#pointToSheet(index)) {
        this.#commitFocusedFormula();
        this.#selectSheet(index);
      }
      return;
    }
    if (this.#formulaReference && this.#surface?.canvas.contains(target)) return;
    if (this.#activeEditor && target !== this.#activeEditor)
      this.#commitCellEdit(this.#activeEditor);
    const actionElement = event
      .composedPath()
      .find(
        (node): node is HTMLElement =>
          node instanceof HTMLElement && node.hasAttribute("data-action"),
      );
    const action = actionElement?.getAttribute("data-action");
    if (actionElement?.localName === "docen-ribbon-button" && event.target !== actionElement)
      return;
    if (action === "open")
      this.shadowRoot?.querySelector<HTMLInputElement>('[data-role="file"]')?.click();
    else if (action === "save")
      void this.saveAs().catch((error: unknown) => this.#showError(error));
    else if (action === "undo") this.#undo();
    else if (action === "redo") this.#redoEdit();
    else if (action === "add-sheet") this.#addSheet();
    else if (action === "insert-function") this.#openFormulaDialog();
    else if (action === "toggle-formula-bar") this.#toggleFormulaBar();
  };

  #onContextMenu = (event: Event): void => {
    if (!(event instanceof MouseEvent)) return;
    if (event.target === this.#activeEditor) {
      event.stopPropagation();
      return;
    }
    const menu = this.shadowRoot?.querySelector("docen-context-menu");
    const canvas = this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    if (!menu || !canvas || !event.composedPath().includes(canvas)) return;
    event.preventDefault();
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    this.#commitFocusedFormula();

    const header = this.#headerAtPoint(event);
    const cell = header ? null : this.#cellAtPoint(event);
    const bounds = this.activeSheet ? SHEET_BOUNDS : null;
    if (!bounds) return;
    const selections = [this.#selectionRange(), ...this.#additionalSelections];
    this.#contextAxis = header?.kind === "row" || header?.kind === "column" ? header.kind : null;
    if (header?.kind === "corner") {
      this.#selected = { row: 1, column: 1 };
      this.#selectionEnd = { row: bounds.rows, column: bounds.columns };
      this.#selectionOverride = {
        startRow: 1,
        endRow: bounds.rows,
        startColumn: 1,
        endColumn: bounds.columns,
      };
      this.#additionalSelections = [];
    } else if (header?.kind === "row") {
      const selected = selections.some(
        (range) =>
          range.startColumn === 1 &&
          range.endColumn === bounds.columns &&
          header.index >= range.startRow &&
          header.index <= range.endRow,
      );
      if (!selected) {
        this.#selected = { row: header.index, column: 1 };
        this.#selectionEnd = { row: header.index, column: bounds.columns };
        this.#selectionOverride = null;
        this.#additionalSelections = [];
      }
    } else if (header?.kind === "column") {
      const selected = selections.some(
        (range) =>
          range.startRow === 1 &&
          range.endRow === bounds.rows &&
          header.index >= range.startColumn &&
          header.index <= range.endColumn,
      );
      if (!selected) {
        this.#selected = { row: 1, column: header.index };
        this.#selectionEnd = { row: bounds.rows, column: header.index };
        this.#selectionOverride = null;
        this.#additionalSelections = [];
      }
    } else if (cell && !selections.some((range) => this.#contains(range, cell.row, cell.column))) {
      this.#selected = this.#selectionOf(cell);
      this.#selectionEnd = { ...this.#selected };
      this.#selectionOverride = null;
      this.#additionalSelections = [];
    }
    this.#updateSelection(true, true);

    const items = this.#contextAxis
      ? [
          { text: workbookText("Insert", menu), event: "insert-axis" },
          { text: workbookText("Delete", menu), event: "delete-axis" },
          { text: "-" },
          { text: workbookText("Hide", menu), event: "hide-axis" },
          {
            text: workbookText(
              this.#contextAxis === "row" ? "Unhide rows" : "Unhide columns",
              menu,
            ),
            event: "unhide-axis",
          },
        ]
      : [
          { text: workbookText("Cut", menu), event: "cut" },
          { text: workbookText("Copy", menu), event: "copy" },
          { text: "-" },
          { text: workbookText("Paste", menu), event: "paste" },
          { text: "-" },
          { text: workbookText("Clear", menu), event: "clear-cell" },
        ];
    menu.setAttribute("items", JSON.stringify(items));
  };

  #onCommand = (event: Event): void => {
    if (!(event instanceof CustomEvent)) return;
    if (event.detail?.event === "font-color" || event.detail?.event === "cell-fill") {
      const value: ColorValue | undefined = event.detail.value;
      if (!value) return;
      const color = value === "none" ? undefined : this.#ribbonColor(value);
      this.#updateSelectedStyle((style) => {
        if (event.detail.event === "font-color") {
          style.font = { ...style.font };
          if (color) style.font.color = color;
          else delete style.font.color;
        } else if (color) {
          style.fill = { type: "solid", patternType: "solid", foregroundColor: color };
        } else delete style.fill;
      });
      return;
    }
    const detail = event.detail as {
      event?: string;
      value?: string;
      pressed?: boolean;
      checked?: boolean;
    } | null;
    const command = detail?.event;
    if (!command || this.dispatchCommand(command, detail.value)) return;
    switch (command) {
      case "add-sheet":
        this.#addSheet(this.#sheetIndex);
        break;
      case "clear-cell":
        this.#clearSelectedContents();
        break;
      case "hide-axis":
        if (this.#contextAxis) this.#setAxisHidden(this.#contextAxis, true);
        break;
      case "unhide-axis":
        if (this.#contextAxis) this.#setAxisHidden(this.#contextAxis, false);
        break;
      case "insert-axis":
        if (this.#contextAxis) this.#insertAxis(this.#contextAxis);
        break;
      case "delete-axis":
        if (this.#contextAxis) this.#deleteAxis(this.#contextAxis);
        break;
      case "axis-visibility":
        if (detail.value === "hide-rows") this.#setAxisHidden("row", true);
        else if (detail.value === "unhide-rows") this.#setAxisHidden("row", false);
        else if (detail.value === "hide-columns") this.#setAxisHidden("column", true);
        else if (detail.value === "unhide-columns") this.#setAxisHidden("column", false);
        break;
      case "axis-structure":
        if (detail.value === "insert-rows") this.#insertAxis("row");
        else if (detail.value === "insert-columns") this.#insertAxis("column");
        else if (detail.value === "delete-rows") this.#deleteAxis("row");
        else if (detail.value === "delete-columns") this.#deleteAxis("column");
        break;
      case "find":
        this.#openFindDialog();
        break;
      case "insert-link":
        this.#openLinkDialog();
        break;
      case "insert-picture":
        this.shadowRoot?.querySelector<HTMLInputElement>('[data-role="image-file"]')?.click();
        break;
      case "insert-shape":
        if (detail.value === "rect" || detail.value === "ellipse") this.#insertShape(detail.value);
        break;
      case "insert-chart":
        this.#insertChart();
        break;
      case "insert-function":
        if (detail.value) this.#insertFunction(detail.value);
        break;
      case "open-formula-dialog":
        this.#openFormulaDialog();
        break;
      case "insert-table":
        this.#insertTable();
        break;
      case "sort":
        if (detail.value === "ascending" || detail.value === "descending")
          this.#sortSelected(detail.value);
        break;
      case "filter":
        if (detail.value) this.#applyFilterCommand(detail.value);
        break;
      case "remove-duplicates":
        this.#removeDuplicates();
        break;
      case "text-to-columns":
        if (
          detail.value === "comma" ||
          detail.value === "tab" ||
          detail.value === "semicolon" ||
          detail.value === "space"
        )
          this.#textToColumns(detail.value);
        break;
      case "copy":
        this.#copyCells(false);
        break;
      case "cut":
        this.#copyCells(true);
        break;
      case "paste":
        void this.#pasteCells(
          detail.value === "values" || detail.value === "formulas" ? detail.value : "all",
        ).catch((error: unknown) => this.#showError(error));
        break;
      case "merge-cells":
        this.#mergeSelectedCells(
          detail.value === "unmerge" || detail.value === "merge" ? detail.value : "center",
        );
        break;
      case "auto-sum":
        this.#autoSum();
        break;
      case "bold":
        this.#updateSelectedStyle((style) => {
          style.font = { ...style.font, bold: detail.pressed ?? !style.font?.bold };
        });
        break;
      case "italic":
        this.#updateSelectedStyle((style) => {
          style.font = { ...style.font, italic: detail.pressed ?? !style.font?.italic };
        });
        break;
      case "underline":
        this.#updateSelectedStyle((style) => {
          style.font = {
            ...style.font,
            underline: detail.pressed === false ? undefined : "single",
          };
        });
        break;
      case "font-name":
        if (detail.value)
          this.#updateSelectedStyle((style) => {
            style.font = { ...style.font, font: detail.value };
          });
        break;
      case "font-size": {
        const size = Number(detail.value);
        if (size < 1 || size > 409 || !Number.isInteger(size * 2)) {
          this.#syncRibbonState();
          this.#showError(
            workbookText("Enter a font size from 1 to 409 in half-point increments.", this),
          );
          break;
        }
        this.#updateSelectedStyle((style) => {
          style.font = { ...style.font, size };
        });
        break;
      }
      case "grow-font":
      case "shrink-font":
        this.#updateSelectedStyle((style) => {
          style.font = {
            ...style.font,
            size: stepFontSize(
              style.font?.size ?? this.#workbook?.fonts?.[0]?.size ?? 11,
              detail.event === "grow-font",
              409,
            ),
          };
        });
        break;
      case "horizontal-align":
        if (detail.value)
          this.#updateSelectedStyle((style) => {
            style.alignment = {
              ...style.alignment,
              horizontal: detail.value as "left" | "center" | "right",
            };
          });
        break;
      case "vertical-align":
        if (detail.value)
          this.#updateSelectedStyle((style) => {
            style.alignment = {
              ...style.alignment,
              vertical: detail.value as "top" | "center" | "bottom",
            };
          });
        break;
      case "wrap-text":
        this.#updateSelectedStyle((style) => {
          style.alignment = {
            ...style.alignment,
            wrapText: detail.pressed ?? !style.alignment?.wrapText,
          };
        });
        break;
      case "number-format":
        if (detail.value)
          this.#updateSelectedStyle((style) => {
            style.numFmt = detail.value === "General" ? undefined : detail.value;
          });
        break;
      case "cell-border":
        this.#applyCellBorder(detail.value);
        break;
      case "percent-style":
        this.#applyPercentStyle();
        break;
      case "comma-style":
        this.#updateSelectedStyle((style) => {
          style.numFmt = "#,##0.00";
        });
        break;
      case "gridlines":
        this.#gridlines = detail.checked ?? !this.#gridlines;
        this.#updateSheetView("showGridLines", this.#gridlines);
        this.#render();
        break;
      case "headings":
        this.#headings = detail.checked ?? !this.#headings;
        this.#updateSheetView("showRowColHeaders", this.#headings);
        this.#render();
        break;
      case "page-margins":
        if (detail.value === "normal" || detail.value === "narrow")
          this.#updatePageLayout((sheet) => {
            const narrow = detail.value === "narrow";
            sheet.pageMargins = {
              ...sheet.pageMargins,
              left: narrow ? 0.25 : 0.7,
              right: narrow ? 0.25 : 0.7,
              top: 0.75,
              bottom: 0.75,
              header: 0.3,
              footer: 0.3,
            };
          });
        break;
      case "page-orientation":
        if (detail.value === "portrait" || detail.value === "landscape") {
          const orientation = detail.value;
          this.#updatePageLayout((sheet) => {
            sheet.pageSetup = {
              ...sheet.pageSetup,
              pageSetupPresent: true,
              orientation,
            };
          });
        }
        break;
      case "page-size":
        if (detail.value === "letter" || detail.value === "a4") {
          const paperSize = detail.value === "letter" ? 1 : 9;
          this.#updatePageLayout((sheet) => {
            sheet.pageSetup = {
              ...sheet.pageSetup,
              pageSetupPresent: true,
              paperSize,
            };
          });
        }
        break;
      case "freeze-panes":
        if (
          detail.value === "freeze" ||
          detail.value === "top-row" ||
          detail.value === "first-column" ||
          detail.value === "unfreeze"
        )
          this.#setFreezePanes(detail.value);
        break;
      case "zoom-in":
        this.#setZoom(this.#zoom + 10);
        break;
      case "zoom-out":
        this.#setZoom(this.#zoom - 10);
        break;
      case "recalculate":
        if (this.#workbook) {
          this.#recalculate();
          this.#render();
          this.#dispatch("docen:change");
        }
        break;
      case "new-comment":
        this.#showCommentsPane(true);
        break;
      case "show-comments":
        this.#showCommentsPane(false);
        break;
      case "open":
        this.shadowRoot?.querySelector<HTMLInputElement>('[data-role="file"]')?.click();
        break;
      case "save":
        void this.saveAs().catch((error: unknown) => this.#showError(error));
        break;
      case "undo":
        this.#undo();
        break;
      case "redo":
        this.#redoEdit();
        break;
    }
  };

  #openFindDialog(): void {
    const root = this.shadowRoot;
    if (!root) return;
    const dialog = root.querySelector("docen-find-replace-dialog") as
      | (HTMLElement & {
          show?: () => void;
        })
      | null;
    if (dialog) {
      dialog.show?.();
      return;
    }
    const created = document.createElement("docen-find-replace-dialog") as HTMLElement & {
      show?: () => void;
    };
    root.append(created);
    created.show?.();
  }

  #openFormulaDialog(): void {
    const root = this.shadowRoot;
    if (!root) return;
    const dialog = root.querySelector("docen-formula-dialog") as
      | (HTMLElement & { show?: () => void })
      | null;
    if (dialog) {
      dialog.show?.();
      return;
    }
    const created = document.createElement("docen-formula-dialog") as HTMLElement & {
      show?: () => void;
    };
    root.append(created);
    created.show?.();
  }

  #openLinkDialog(): void {
    const cell = this.#cellOf(this.activeSheet, this.#selected.row, this.#selected.column);
    const hyperlink = this.#hyperlinkOf(this.#selected);
    const root = this.shadowRoot;
    if (!root) return;
    const dialog = root.querySelector("docen-link-dialog") as
      | (HTMLElement & {
          show?: (values?: Partial<LinkValues>) => void;
        })
      | null;
    const values = {
      text: this.#entryOf(cell),
      href: hyperlink?.url ?? hyperlink?.location ?? "",
    };
    if (dialog) {
      dialog.show?.(values);
      return;
    }
    const created = document.createElement("docen-link-dialog") as HTMLElement & {
      show?: (values?: Partial<LinkValues>) => void;
    };
    root.append(created);
    created.show?.(values);
  }

  #onFindReplace = (event: Event): void => {
    if (!(event instanceof CustomEvent)) return;
    const detail = event as CustomEvent<Partial<WorkbookFindRequest>>;
    const request = detail.detail;
    if (
      (request.action !== "find-next" &&
        request.action !== "replace-next" &&
        request.action !== "replace-all") ||
      typeof request.find !== "string"
    )
      return;
    this.#runFindReplace({
      action: request.action,
      find: request.find,
      replace: typeof request.replace === "string" ? request.replace : "",
      caseSensitive: request.caseSensitive === true,
      wholeWord: request.wholeWord === true,
      wildcard: request.wildcard === true,
    });
  };

  #onFormulaInsert = (event: Event): void => {
    if (!(event instanceof CustomEvent)) return;
    const name = (event.detail as { name?: unknown } | null)?.name;
    if (typeof name === "string") this.#insertFunction(name);
  };

  #onLinkOk = (event: Event): void => {
    if (!(event instanceof CustomEvent)) return;
    const detail = event as CustomEvent<LinkValues>;
    const values = detail.detail;
    if (!values || typeof values.href !== "string" || typeof values.text !== "string") return;
    const sheet = this.activeSheet;
    if (!sheet) return;
    const before = structuredClone(sheet);
    const reference = this.#selectedReference();
    const existingHyperlink = sheet.hyperlinks?.find((item) => item.cell === reference);
    if (values.href === "") {
      if (sheet.hyperlinks) {
        sheet.hyperlinks = sheet.hyperlinks.filter((item) => item.cell !== reference);
        if (sheet.hyperlinks.length === 0) delete sheet.hyperlinks;
      }
    } else {
      const hyperlink = { ...existingHyperlink };
      delete hyperlink.location;
      sheet.hyperlinks = [
        ...(sheet.hyperlinks?.filter((item) => item.cell !== reference) ?? []),
        {
          ...hyperlink,
          cell: reference,
          url: values.href,
          ...(values.text ? { display: values.text } : { display: undefined }),
        },
      ];
      const cell = this.#cellOf(sheet, this.#selected.row, this.#selected.column);
      if (values.text !== "" && values.text !== this.#entryOf(cell)) {
        const target = this.#findCell(sheet, this.#selected.row, this.#selected.column);
        this.#applyEntry(
          target ?? this.#cellAt(sheet, this.#selected.row, this.#selected.column),
          values.text,
        );
      }
    }
    const after = structuredClone(sheet);
    if (JSON.stringify(before) === JSON.stringify(after)) return;
    this.#history.push({
      kind: "worksheet",
      sheet,
      before,
      after,
      previousSelected: { ...this.#selected },
      nextSelected: { ...this.#selected },
    });
    this.#redo = [];
    this.#recalculate(true);
    this.#render();
    this.#dispatch("docen:change");
  };

  #onCommentCreate = (event: Event): void => {
    if (!(event instanceof CustomEvent)) return;
    const detail = event.detail as { text?: unknown } | null;
    if (typeof detail?.text !== "string" || detail.text.trim() === "") return;
    const sheet = this.activeSheet;
    if (!sheet) return;
    const before = structuredClone(sheet);
    const comments = (sheet.comments ??= []);
    comments.push({
      cell: this.#selectedReference(),
      author: "You",
      text: detail.text.trim(),
    });
    this.#recordWorksheetChange(sheet, before);
  };

  #onCommentSelect = (event: Event): void => {
    if (!(event instanceof CustomEvent)) return;
    const detail = event.detail as WorkbookCommentEvent | null;
    if (typeof detail?.id !== "number") return;
    const comment = this.activeSheet?.comments?.[detail.id];
    if (!comment) return;
    const position = parseA1Cell(comment.cell);
    if (!position) return;
    this.#selected = this.#selectionOf({ row: position.row, column: position.col });
    this.#selectionEnd = { ...this.#selected };
    this.#additionalSelections = [];
    this.#updateSelection();
  };

  #onCommentUpdate = (event: Event): void => {
    if (!(event instanceof CustomEvent)) return;
    const detail = event.detail as WorkbookCommentEvent | null;
    if (typeof detail?.id !== "number" || typeof detail.text !== "string") return;
    const sheet = this.activeSheet;
    const comment = sheet?.comments?.[detail.id];
    if (!sheet || !comment || detail.text.trim() === "") return;
    const before = structuredClone(sheet);
    comment.text = detail.text.trim();
    this.#recordWorksheetChange(sheet, before);
  };

  #onCommentDelete = (event: Event): void => {
    if (!(event instanceof CustomEvent)) return;
    const detail = event.detail as WorkbookCommentEvent | null;
    if (typeof detail?.id !== "number") return;
    const sheet = this.activeSheet;
    if (!sheet?.comments?.[detail.id]) return;
    const before = structuredClone(sheet);
    sheet.comments.splice(detail.id, 1);
    if (sheet.comments.length === 0) delete sheet.comments;
    this.#recordWorksheetChange(sheet, before);
  };

  #runFindReplace(request: WorkbookFindRequest): void {
    if (request.find === "") return;
    const matches = this.#matchesOf(request);
    if (matches.length === 0) return;
    if (request.action === "find-next") {
      this.#selectMatch(this.#nextMatch(matches, false));
      return;
    }
    const targets = request.action === "replace-all" ? matches : [this.#nextMatch(matches, true)];
    const entries: CellChangeEntry[] = [];
    const replacePattern = this.#patternOf(request, request.action === "replace-all");
    if (!replacePattern) return;
    if (
      targets.some((match) =>
        this.#isArrayFormulaFollower(this.activeSheet!, match.row, match.column),
      )
    ) {
      this.#rejectArrayFormulaEdit();
      return;
    }
    for (const match of targets) {
      const replacement = match.value.replace(replacePattern, () => request.replace);
      if (replacement === match.value) continue;
      const before = structuredClone(match.cell);
      this.#applyEntry(match.cell, replacement);
      entries.push({
        sheet: this.activeSheet!,
        row: match.rowOptions,
        cell: match.cell,
        before,
        after: structuredClone(match.cell),
        rowCreated: false,
        cellCreated: false,
        rowsPresent: true,
        cellsPresent: true,
      });
    }
    if (entries.length === 0) return;
    this.#recalculate(true);
    for (const entry of entries) entry.after = structuredClone(entry.cell);
    this.#history.push({ kind: "cells", entries });
    this.#redo = [];
    this.#selectMatch(targets[0]!);
    this.#render();
    this.#dispatch("docen:change");
  }

  #matchesOf(request: WorkbookFindRequest): WorkbookMatch[] {
    const sheet = this.activeSheet;
    const pattern = this.#patternOf(request, false);
    if (!sheet || !pattern) return [];
    const matches: WorkbookMatch[] = [];
    for (const [rowIndex, row] of (sheet.rows ?? []).entries()) {
      const rowNumber = row.rowNumber ?? rowIndex + 1;
      for (const [cellIndex, cell] of (row.cells ?? []).entries()) {
        const reference = cell.reference ?? this.#referenceOf(rowNumber, cellIndex + 1);
        const position = parseA1Cell(reference);
        if (!position) continue;
        const value = this.#entryOf(cell);
        pattern.lastIndex = 0;
        if (pattern.test(value))
          matches.push({ row: position.row, column: position.col, cell, rowOptions: row, value });
      }
    }
    return matches.sort((left, right) => left.row - right.row || left.column - right.column);
  }

  #patternOf(request: WorkbookFindRequest, global: boolean): RegExp | undefined {
    const source = request.wildcard
      ? wordWildcardToRegExp(request.find)
      : request.find.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const wrapped = request.wholeWord ? `\\b(?:${source})\\b` : source;
    try {
      return new RegExp(wrapped, `${request.caseSensitive ? "" : "i"}${global ? "g" : ""}`);
    } catch {
      return undefined;
    }
  }

  #nextMatch(matches: readonly WorkbookMatch[], includeSelected: boolean): WorkbookMatch {
    const selected = matches.find(
      (match) => match.row === this.#selected.row && match.column === this.#selected.column,
    );
    if (includeSelected && selected) return selected;
    return (
      matches.find(
        (match) =>
          match.row > this.#selected.row ||
          (match.row === this.#selected.row && match.column > this.#selected.column),
      ) ?? matches[0]!
    );
  }

  #selectMatch(match: WorkbookMatch): void {
    this.#selected = this.#selectionOf({ row: match.row, column: match.column });
    this.#selectionEnd = { ...this.#selected };
    this.#additionalSelections = [];
    this.#updateSelection();
  }

  #onZoomChange = (event: Event): void => {
    if (!(event instanceof CustomEvent)) return;
    const zoom = event.detail as { zoom?: unknown } | null;
    if (typeof zoom?.zoom === "number") this.#setZoom(zoom.zoom);
  };

  #clearEndMode = (): void => {
    if (!this.#endMode) return;
    this.#endMode = false;
    this.#updateSelectionStatus();
  };

  #onKeyDown = (event: Event): void => {
    if (!(event instanceof KeyboardEvent) || event.isComposing) return;
    const target = event.target;
    const canvas = this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    if (target instanceof HTMLInputElement && target.dataset.role === "name") {
      if (event.key !== "Enter" && event.key !== "Escape") return;
      event.preventDefault();
      if (event.key === "Enter") this.#applyNameBox(target);
      else target.value = this.#selectionReference();
      canvas?.focus({ preventScroll: true });
      return;
    }
    if (!canvas || !(target instanceof Node) || !canvas.contains(target)) return;
    const editing = this.#activeEditor;
    if (editing && target === editing) {
      if (this.#onFormulaReferenceKey(event, editing)) return;
      if (event.key === "Enter" && event.altKey) {
        event.preventDefault();
        this.#cellInput?.insertLineBreak();
        return;
      }
      if (event.key === "Enter") {
        event.preventDefault();
        if (event.ctrlKey || event.metaKey) this.#writeSelectedCells(editing.value);
        else {
          this.#commitCellEdit(editing);
          this.#advanceCell("Enter", event.shiftKey);
        }
        this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]')?.focus();
      } else if (event.key === "Tab") {
        event.preventDefault();
        this.#commitCellEdit(editing);
        this.#advanceCell("Tab", event.shiftKey);
        this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]')?.focus();
      } else if (event.key === "Escape") {
        event.preventDefault();
        this.#discardCellEdit();
        this.#updateFormulaBar();
        canvas.focus();
      }
      return;
    }
    if (target instanceof HTMLInputElement || !this.#workbook) return;
    const primaryModifier = event.ctrlKey || event.metaKey;
    if (event.key === "End" && !primaryModifier && !event.altKey && !event.shiftKey) {
      event.preventDefault();
      if (!event.repeat && this.activeSheet) {
        this.#endMode = !this.#endMode;
        this.#updateSelectionStatus();
      }
      return;
    }
    if (["Shift", "Control", "Meta", "Alt"].includes(event.key)) return;
    const endMode = this.#endMode;
    this.#clearEndMode();
    if (endMode && event.key === "Escape") {
      event.preventDefault();
      return;
    }
    if (event.key === "Escape" && this.#clipboard) {
      event.preventDefault();
      this.#clipboard = null;
      return;
    }
    if (event.key === "F11" && event.shiftKey && !primaryModifier && !event.altKey) {
      event.preventDefault();
      this.#addSheet(this.#sheetIndex);
      return;
    }
    if (primaryModifier && event.key === "Backspace" && !event.shiftKey && !event.altKey) {
      event.preventDefault();
      this.#scrollCellIntoView(this.#selected);
      if (this.activeSheet) this.#renderGrid(this.activeSheet);
      return;
    }
    if (primaryModifier && event.shiftKey && event.key === "%") {
      event.preventDefault();
      this.#applyPercentStyle();
      return;
    }
    if (event.key.toLowerCase() === "u" && event.ctrlKey && event.shiftKey) {
      event.preventDefault();
      this.#toggleFormulaBar();
      return;
    }
    if (primaryModifier && event.key.toLowerCase() === "c") {
      event.preventDefault();
      this.#copyCells(false);
      return;
    }
    if (primaryModifier && event.key.toLowerCase() === "x") {
      event.preventDefault();
      this.#copyCells(true);
      return;
    }
    if (primaryModifier && event.key.toLowerCase() === "v") {
      event.preventDefault();
      void this.#pasteCells("all").catch((error: unknown) => this.#showError(error));
      return;
    }
    if (primaryModifier && event.key.toLowerCase() === "z") {
      event.preventDefault();
      this.#undo();
      return;
    }
    if (primaryModifier && event.key.toLowerCase() === "y") {
      event.preventDefault();
      this.#redoEdit();
      return;
    }
    if (primaryModifier && (event.key === "PageUp" || event.key === "PageDown")) {
      const direction = event.key === "PageUp" ? -1 : 1;
      const visible = (this.#workbook.worksheets ?? [])
        .map((sheet, index) => ({ sheet, index }))
        .filter(({ sheet }) => sheet.state === undefined || sheet.state === "visible");
      const current = visible.findIndex(({ index }) => index === this.#sheetIndex);
      const next = visible[current + direction];
      if (next) {
        event.preventDefault();
        this.#selectSheet(next.index);
      }
      return;
    }
    if (primaryModifier && event.key.toLowerCase() === "a") {
      event.preventDefault();
      const sheet = this.activeSheet;
      if (!sheet) return;
      const bounds = SHEET_BOUNDS;
      const current = this.#selectionRange();
      const repeated =
        this.#lastSelectAllRange !== null &&
        current.startRow === this.#lastSelectAllRange.startRow &&
        current.endRow === this.#lastSelectAllRange.endRow &&
        current.startColumn === this.#lastSelectAllRange.startColumn &&
        current.endColumn === this.#lastSelectAllRange.endColumn;
      const region = repeated ? undefined : this.#usedRangeContaining(sheet, this.#selected);
      const selection = region ?? {
        startRow: 1,
        endRow: bounds.rows,
        startColumn: 1,
        endColumn: bounds.columns,
      };
      this.#selectionOverride = selection;
      this.#selectionEnd = { ...this.#selected };
      this.#additionalSelections = [];
      this.#updateSelection(true, true);
      this.#lastSelectAllRange = region ?? null;
    } else if (event.key === " " && primaryModifier && event.shiftKey) {
      event.preventDefault();
      const bounds = this.activeSheet ? SHEET_BOUNDS : null;
      if (!bounds) return;
      this.#selectionOverride = {
        startRow: 1,
        endRow: bounds.rows,
        startColumn: 1,
        endColumn: bounds.columns,
      };
      this.#selectionEnd = { ...this.#selected };
      this.#additionalSelections = [];
      this.#updateSelection(true, true);
    } else if (event.key === " " && primaryModifier) {
      event.preventDefault();
      const bounds = this.activeSheet ? SHEET_BOUNDS : null;
      if (!bounds) return;
      this.#selectionOverride = {
        startRow: 1,
        endRow: bounds.rows,
        startColumn: this.#selected.column,
        endColumn: this.#selected.column,
      };
      this.#selectionEnd = { ...this.#selected };
      this.#additionalSelections = [];
      this.#updateSelection(true, true);
    } else if (event.key === " " && event.shiftKey) {
      event.preventDefault();
      const bounds = this.activeSheet ? SHEET_BOUNDS : null;
      if (!bounds) return;
      this.#selectionOverride = {
        startRow: this.#selected.row,
        endRow: this.#selected.row,
        startColumn: 1,
        endColumn: bounds.columns,
      };
      this.#selectionEnd = { ...this.#selected };
      this.#additionalSelections = [];
      this.#updateSelection(true, true);
    } else if (primaryModifier && event.key === "Home") {
      event.preventDefault();
      this.#navigateTo(this.#selectionOf({ row: 1, column: 1 }), event.shiftKey);
    } else if (primaryModifier && event.key === "End") {
      event.preventDefault();
      const sheet = this.activeSheet;
      if (!sheet) return;
      const used = this.#usedRangeOf(sheet);
      const destination = this.#selectionOf({
        row: used?.endRow ?? 1,
        column: used?.endColumn ?? 1,
      });
      this.#navigateTo(destination, event.shiftKey);
    } else if (event.key.startsWith("Arrow")) {
      const delta = {
        ArrowDown: [1, 0],
        ArrowUp: [-1, 0],
        ArrowLeft: [0, -1],
        ArrowRight: [0, 1],
      }[event.key];
      if (delta) {
        event.preventDefault();
        if (primaryModifier || endMode) this.#jumpSelection(delta[0], delta[1], event.shiftKey);
        else this.#moveSelection(delta[0], delta[1], event.shiftKey);
      }
    } else if (event.key === "Home") {
      event.preventDefault();
      const origin = event.shiftKey ? this.#selectionEnd : this.#selected;
      this.#navigateTo(this.#selectionOf({ row: origin.row, column: 1 }), event.shiftKey);
    } else if (event.key === "PageDown" || event.key === "PageUp") {
      event.preventDefault();
      const sheet = this.activeSheet;
      if (!this.#surface || !sheet) return;
      const viewport = this.#surface.viewport(
        this.#metricsOf(sheet),
        frozenPaneOf(sheet, SHEET_BOUNDS),
        this.#zoom / 100,
      );
      const direction = event.key === "PageDown" ? 1 : -1;
      const origin = event.shiftKey ? this.#selectionEnd : this.#selected;
      const destination = event.altKey
        ? viewport.page("x", origin.column, direction)
        : viewport.page("y", origin.row, direction);
      if (destination === undefined) return;
      const cell = event.altKey
        ? { ...origin, column: destination }
        : { ...origin, row: destination };
      this.#navigateTo(this.#selectionOf(cell), event.shiftKey);
    } else if (event.key === "F2") {
      event.preventDefault();
      this.#startCellEdit();
    } else if (
      (event.key === "Enter" || event.key === "Tab") &&
      !primaryModifier &&
      !event.altKey
    ) {
      event.preventDefault();
      this.#advanceCell(event.key, event.shiftKey);
    } else if (
      (event.key === "Delete" || event.key === "Backspace") &&
      !event.ctrlKey &&
      !event.metaKey &&
      !event.altKey
    ) {
      event.preventDefault();
      this.#clearSelectedContents();
    } else if (event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey) {
      event.preventDefault();
      this.#startCellEdit(event.key);
    }
  };

  #applyNameBox(field: HTMLInputElement): void {
    if (field.value === this.#selectionReference()) return;
    const addresses = field.value.split(",");
    const selections = addresses
      .map((part) => parseCellRange(part.trim().toUpperCase()))
      .filter((range) => range !== undefined);
    const [first, ...additional] = selections;
    if (!first || selections.length !== addresses.length) {
      field.value = this.#selectionReference();
      return;
    }
    const anchor = this.#selectionOf({ row: first.startRow, column: first.startColumn });
    this.#selected = anchor;
    const merged = this.activeSheet
      ? this.#mergeContaining(this.activeSheet, anchor.row, anchor.column)
      : undefined;
    this.#selectionEnd =
      merged && first.endRow <= merged.endRow && first.endColumn <= merged.endColumn
        ? { ...anchor }
        : { row: first.endRow, column: first.endColumn };
    this.#additionalSelections = additional;
    this.#updateSelection();
  }

  #onChange = (event: Event): void => {
    const target = event.target;
    if (!(target instanceof HTMLInputElement)) return;
    if (target.dataset.role === "name") {
      this.#applyNameBox(target);
      return;
    }
    if (target.dataset.role === "image-file") {
      const file = target.files?.[0];
      target.value = "";
      if (file)
        void this.#insertPictureFile(file).catch((error: unknown) => this.#showError(error));
      return;
    }
    if (target.dataset.role !== "file" || !target.files?.[0]) return;
    void this.openXLSX(target.files[0]).catch((error: unknown) => this.#showError(error));
    target.value = "";
  };

  async #insertPictureFile(file: File): Promise<void> {
    const sheet = this.activeSheet;
    const type = PICTURE_TYPES.get(file.type);
    if (!sheet || !type) return;
    const position = { ...this.#selected };
    const data = await readFileAsDataURL(file);
    const before = structuredClone(sheet);
    const pictures = (sheet.images ??= []);
    pictures.push({
      col: position.column,
      row: position.row,
      toCol: Math.min(MAX_COLUMNS, position.column + 3),
      toRow: Math.min(MAX_ROWS, position.row + 7),
      data,
      type,
      name: file.name || `Picture ${pictures.length + 1}`,
    });
    const after = structuredClone(sheet);
    this.#history.push({
      kind: "worksheet",
      sheet,
      before,
      after,
      previousSelected: position,
      nextSelected: position,
    });
    this.#redo = [];
    this.#render();
    this.#dispatch("docen:change");
  }

  #insertShape(geometry: "rect" | "ellipse"): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    const position = { ...this.#selected };
    const before = structuredClone(sheet);
    (sheet.shapes ??= []).push({
      col: position.column,
      row: position.row,
      toCol: Math.min(MAX_COLUMNS, position.column + 3),
      toRow: Math.min(MAX_ROWS, position.row + 5),
      properties: {
        geometry,
        fill: "FFFFFF",
        outline: { width: "1pt", color: "808080" },
      },
      name: geometry === "rect" ? "Rectangle" : "Oval",
    });
    const after = structuredClone(sheet);
    this.#history.push({
      kind: "worksheet",
      sheet,
      before,
      after,
      previousSelected: position,
      nextSelected: position,
    });
    this.#redo = [];
    this.#render();
    this.#dispatch("docen:change");
  }

  #insertChart(): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    const range = this.#selectionRange();
    const hasCategoryColumn = range.endColumn > range.startColumn;
    const firstSeriesColumn = hasCategoryColumn ? range.startColumn + 1 : range.startColumn;
    const categories = hasCategoryColumn
      ? Array.from({ length: range.endRow - range.startRow }, (_, index) =>
          this.#displayOf(this.#cellOf(sheet, range.startRow + index + 1, range.startColumn)),
        )
      : undefined;
    const series: Array<{ name: string; values: Array<number | null> }> = [];
    for (let column = firstSeriesColumn; column <= range.endColumn; column++) {
      const values = Array.from({ length: range.endRow - range.startRow }, (_, index) => {
        const cell = this.#cellOf(sheet, range.startRow + index + 1, column);
        return typeof cell.value === "number" ? cell.value : null;
      });
      if (values.every((value) => value === null)) continue;
      series.push({
        name: this.#displayOf(this.#cellOf(sheet, range.startRow, column)),
        values,
      });
    }
    if (series.length === 0) return;
    const position = { ...this.#selected };
    const before = structuredClone(sheet);
    (sheet.charts ??= []).push({
      type: "column",
      col: position.column,
      row: position.row,
      toCol: Math.min(MAX_COLUMNS, position.column + 6),
      toRow: Math.min(MAX_ROWS, position.row + 14),
      ...(categories ? { categories } : {}),
      series,
      title: "Chart",
      showLegend: series.length > 1,
    });
    const after = structuredClone(sheet);
    this.#history.push({
      kind: "worksheet",
      sheet,
      before,
      after,
      previousSelected: position,
      nextSelected: position,
    });
    this.#redo = [];
    this.#render();
    this.#dispatch("docen:change");
  }

  #onFormulaChange = (event: Event): void => {
    const target = event.target;
    if (target instanceof HTMLTextAreaElement) this.#commitFormula(target);
    if (event.type === "blur") {
      this.#formulaPointMode = true;
      this.#clearFormulaReference();
    }
  };

  #onFormulaFocus = (): void => {
    if (!this.#activeEditor) return;
    this.#syncCellDraft();
    this.#discardCellEdit();
  };

  #commitFormula(input: HTMLTextAreaElement): void {
    const value = input.value;
    this.#returnToFormulaOrigin();
    const cell = this.#cellOf(this.activeSheet, this.#selected.row, this.#selected.column);
    if (value !== this.#entryOf(cell)) this.#writeCell(value);
  }

  #commitFocusedFormula(): void {
    const formula = this.#formulaField();
    if (formula && formula === this.shadowRoot?.activeElement) this.#commitFormula(formula);
  }

  #onFormulaKeyDown = (event: KeyboardEvent): void => {
    if (event.isComposing) return;
    const target = event.currentTarget;
    if (!(target instanceof HTMLTextAreaElement)) return;
    if (this.#onFormulaReferenceKey(event, target)) return;
    if (event.key.toLowerCase() === "u" && event.ctrlKey && event.shiftKey) {
      event.preventDefault();
      this.#toggleFormulaBar();
      return;
    }
    if (event.key === "Enter" && event.altKey) {
      event.preventDefault();
      this.#clearFormulaReference();
      const start = target.selectionStart;
      const end = target.selectionEnd;
      target.setRangeText("\n", start, end, "end");
      if (
        this.shadowRoot?.querySelector<HTMLElement>('[data-role="formula-panel"]')?.dataset
          .expanded !== "true"
      )
        this.#toggleFormulaBar();
      return;
    }
    if (event.key === "Enter" || event.key === "Tab") {
      event.preventDefault();
      const value = target.value;
      this.#returnToFormulaOrigin();
      if (event.key === "Enter" && (event.ctrlKey || event.metaKey))
        this.#writeSelectedCells(value);
      else {
        this.#writeCell(value);
        this.#advanceCell(event.key, event.shiftKey);
      }
      this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]')?.focus();
    } else if (event.key === "Escape") {
      event.preventDefault();
      this.#returnToFormulaOrigin();
      this.#clearFormulaReference();
      this.#updateFormulaBar();
      this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]')?.focus();
    }
  };

  #headerRange(kind: "row" | "column", index: number): CellRange {
    return kind === "row"
      ? { startRow: index, endRow: index, startColumn: 1, endColumn: SHEET_BOUNDS.columns }
      : { startRow: 1, endRow: SHEET_BOUNDS.rows, startColumn: index, endColumn: index };
  }

  #sameRange(left: CellRange, right: CellRange): boolean {
    return (
      left.startRow === right.startRow &&
      left.endRow === right.endRow &&
      left.startColumn === right.startColumn &&
      left.endColumn === right.endColumn
    );
  }

  #clampPointerToGrid(position: PointerPosition): PointerPosition {
    const grid = this.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
    if (!grid) return position;
    const rect = grid.getBoundingClientRect();
    return {
      clientX: Math.min(rect.right - 1, Math.max(rect.left + 1, position.clientX)),
      clientY: Math.min(rect.bottom - 1, Math.max(rect.top + 1, position.clientY)),
    };
  }

  #updateHeaderSelection(position: PointerPosition): void {
    if (!this.#headerSelection) return;
    const header = this.#headerAtPoint(position);
    const cell = header ? undefined : this.#cellAtPoint(this.#clampPointerToGrid(position));
    const index =
      header?.kind === this.#headerSelection.kind
        ? header.index
        : this.#headerSelection.kind === "row"
          ? cell?.row
          : cell?.column;
    if (index === undefined) return;
    if (this.#modifiedSelection) {
      this.#updateModifiedSelection(this.#headerRange(this.#headerSelection.kind, index));
      return;
    }
    const bounds = SHEET_BOUNDS;
    if (this.#headerSelection.kind === "row") {
      this.#selectionEnd = { row: index, column: bounds.columns };
    } else {
      this.#selectionEnd = { row: bounds.rows, column: index };
    }
    this.#updateSelection(false);
  }

  #rangeAtCell(sheet: WorksheetOptions, cell: { row: number; column: number }): CellRange {
    return (
      this.#mergeContaining(sheet, cell.row, cell.column) ?? {
        startRow: cell.row,
        endRow: cell.row,
        startColumn: cell.column,
        endColumn: cell.column,
      }
    );
  }

  #updateCellSelection(cell: { row: number; column: number }): void {
    const sheet = this.activeSheet;
    if (this.#modifiedSelection && sheet) {
      this.#updateModifiedSelection(this.#rangeAtCell(sheet, cell));
    } else {
      this.#selectionEnd = this.#selectionOf(cell);
      this.#updateSelection(false);
    }
  }

  #startModifiedSelection(sheet: WorksheetOptions, anchor: CellRange): void {
    const ranges = [this.#displayedSelection(sheet), ...this.#additionalSelections];
    const uncovered = ranges.reduce(
      (remaining, range) => remaining.flatMap((area) => subtractRange(area, range)),
      [anchor],
    );
    const subtract = uncovered.length === 0;
    this.#modifiedSelection = {
      anchor,
      active: subtract
        ? { ...this.#selected }
        : { row: anchor.startRow, column: anchor.startColumn },
      ranges,
      subtract,
    };
  }

  #updateModifiedSelection(end: CellRange): void {
    const gesture = this.#modifiedSelection;
    const sheet = this.activeSheet;
    if (!gesture || !sheet) return;
    const area = {
      startRow: Math.min(gesture.anchor.startRow, end.startRow),
      endRow: Math.max(gesture.anchor.endRow, end.endRow),
      startColumn: Math.min(gesture.anchor.startColumn, end.startColumn),
      endColumn: Math.max(gesture.anchor.endColumn, end.endColumn),
    };
    const ranges = gesture.ranges.flatMap((range) => subtractRange(range, area));
    if (!gesture.subtract) ranges.unshift(area);
    if (ranges.length === 0) ranges.push(this.#rangeAtCell(sheet, gesture.active));
    const activeIndex = ranges.findIndex((range) =>
      containsCell(range, gesture.active.row, gesture.active.column),
    );
    const [primary] = ranges.splice(Math.max(0, activeIndex), 1);
    if (!primary) return;
    this.#selected =
      activeIndex < 0 ? { row: primary.startRow, column: primary.startColumn } : gesture.active;
    this.#selectionEnd = { ...this.#selected };
    this.#selectionOverride = primary;
    this.#additionalSelections = ranges;
    this.#updateSelection(false, true);
  }

  #scheduleSelectionAutoScroll(position: PointerPosition): void {
    this.#selectionPointer = { clientX: position.clientX, clientY: position.clientY };
    if (!this.#draggingSelection || this.#selectionScrollFrame !== null) return;
    if (typeof requestAnimationFrame !== "function") return;
    const tick = (): void => {
      this.#selectionScrollFrame = null;
      if (!this.#draggingSelection || !this.#selectionPointer) return;
      const grid = this.shadowRoot?.querySelector<HTMLElement>('[data-role="grid"]');
      if (!grid) return;
      const rect = grid.getBoundingClientRect();
      const edge = 28;
      const distance = (coordinate: number, start: number, end: number): number => {
        if (coordinate < start + edge) return coordinate - (start + edge);
        if (coordinate > end - edge) return coordinate - (end - edge);
        return 0;
      };
      const deltaX = distance(this.#selectionPointer.clientX, rect.left, rect.right);
      const deltaY = distance(this.#selectionPointer.clientY, rect.top, rect.bottom);
      const scrollX = this.#headerSelection?.kind === "row" ? 0 : deltaX;
      const scrollY = this.#headerSelection?.kind === "column" ? 0 : deltaY;
      if (scrollX === 0 && scrollY === 0) return;
      const scrollLeft = grid.scrollLeft;
      const scrollTop = grid.scrollTop;
      grid.scrollLeft += Math.sign(scrollX) * Math.min(48, Math.max(8, Math.abs(scrollX)));
      grid.scrollTop += Math.sign(scrollY) * Math.min(48, Math.max(8, Math.abs(scrollY)));
      if (grid.scrollLeft === scrollLeft && grid.scrollTop === scrollTop) return;
      if (this.#headerSelection) this.#updateHeaderSelection(this.#selectionPointer);
      else {
        const cell = this.#cellAtPoint(this.#clampPointerToGrid(this.#selectionPointer));
        if (cell) this.#updateCellSelection(cell);
      }
      this.#selectionScrollFrame = requestAnimationFrame(tick);
    };
    this.#selectionScrollFrame = requestAnimationFrame(tick);
  }

  #stopSelectionAutoScroll(): void {
    if (this.#selectionScrollFrame !== null && typeof cancelAnimationFrame === "function")
      cancelAnimationFrame(this.#selectionScrollFrame);
    this.#selectionScrollFrame = null;
    this.#selectionPointer = null;
  }

  #fillHandleAtPoint(event: PointerPosition): CellRange | null {
    const sheet = this.activeSheet;
    const surface = this.#surface;
    if (!sheet || !surface || this.#additionalSelections.length > 0) return null;
    const range = this.#displayedSelection(sheet);
    const metrics = this.#metricsOf(sheet);
    const viewport = surface.viewport(metrics, frozenPaneOf(sheet, SHEET_BOUNDS), this.#zoom / 100);
    const x = viewport.columnX(range.endColumn) + metrics.columnWidth(range.endColumn);
    const y = viewport.rowY(range.endRow) + metrics.rowHeight(range.endRow);
    const { localX, localY } = viewport.point(event.clientX, event.clientY);
    return Math.abs(localX - x) <= 7 && Math.abs(localY - y) <= 7 ? range : null;
  }

  #fillDownFromHandle(range: CellRange): void {
    const sheet = this.activeSheet;
    if (!sheet || this.#headerSelection || range.endRow === MAX_ROWS) return;
    let limit = MAX_ROWS;
    for (const merge of sheet.mergeCells ?? []) {
      const merged = parseCellRange(merge.ref);
      if (
        !merged ||
        merged.endColumn < range.startColumn ||
        merged.startColumn > range.endColumn ||
        merged.endRow < range.startRow
      )
        continue;
      if (merged.startRow <= range.endRow) return;
      limit = Math.min(limit, merged.startRow - 1);
    }

    const adjacentRows = new Set<number>();
    let hasSource = false;
    for (const [rowIndex, row] of (sheet.rows ?? []).entries()) {
      const rowNumber = row.rowNumber ?? rowIndex + 1;
      if (rowNumber < range.startRow || rowNumber > limit) continue;
      for (const [cellIndex, cell] of (row.cells ?? []).entries()) {
        if (cell.value == null && cell.formula === undefined && cell.error === undefined) continue;
        const column = cell.reference ? parseA1Cell(cell.reference)?.col : cellIndex + 1;
        if (column === undefined) continue;
        if (column === range.startColumn - 1 || column === range.endColumn + 1)
          adjacentRows.add(rowNumber);
        if (column < range.startColumn || column > range.endColumn) continue;
        if (rowNumber <= range.endRow) hasSource = true;
        else limit = Math.min(limit, rowNumber - 1);
      }
    }
    if (!hasSource) return;
    let endRow = range.endRow;
    while (endRow < limit && adjacentRows.has(endRow + 1)) endRow += 1;
    if (endRow === range.endRow) return;
    this.#fillSelection({ range, target: { row: endRow, column: range.endColumn } }, true);
  }

  #fillSelection(fill: FillDrag, selectResult = false): void {
    const sheet = this.activeSheet;
    const target = fill.target;
    if (!sheet || !target) return;
    const source = fill.range;
    if (this.#contains(source, target.row, target.column)) return;
    const bounds = SHEET_BOUNDS;
    const endRow = Math.min(bounds.rows, Math.max(source.endRow, target.row));
    const startRow = Math.max(1, Math.min(source.startRow, target.row));
    const endColumn = Math.min(bounds.columns, Math.max(source.endColumn, target.column));
    const startColumn = Math.max(1, Math.min(source.startColumn, target.column));
    const rowCount = source.endRow - source.startRow + 1;
    const columnCount = source.endColumn - source.startColumn + 1;
    const fillCount =
      (endRow - startRow + 1) * (endColumn - startColumn + 1) - rowCount * columnCount;
    if (fillCount > MAX_FILL_CELLS) {
      this.#showError(workbookText("Edit up to 100,000 cells at a time.", this));
      return;
    }
    const destinations = subtractRange({ startRow, endRow, startColumn, endColumn }, source);
    if (this.#rejectLockedEdit(sheet, destinations)) return;
    if (destinations.some((range) => this.#hasArrayFormulaFollower(sheet, range))) {
      this.#rejectArrayFormulaEdit();
      return;
    }
    const verticalValues = Array.from(
      { length: rowCount },
      (_, offset) => this.#cellOf(sheet, source.startRow + offset, source.startColumn).value,
    );
    const horizontalValues = Array.from(
      { length: columnCount },
      (_, offset) => this.#cellOf(sheet, source.startRow, source.startColumn + offset).value,
    );
    const verticalDateSeries =
      columnCount === 1 &&
      rowCount >= 2 &&
      verticalValues.every((value): value is Date => value instanceof Date);
    const horizontalDateSeries =
      rowCount === 1 &&
      columnCount >= 2 &&
      horizontalValues.every((value): value is Date => value instanceof Date);
    const verticalTextSeries =
      columnCount === 1 && rowCount >= 2 ? textSeriesOf(verticalValues) : undefined;
    const horizontalTextSeries =
      rowCount === 1 && columnCount >= 2 ? textSeriesOf(horizontalValues) : undefined;
    const verticalSeries =
      columnCount === 1 &&
      rowCount >= 2 &&
      verticalValues.every((value): value is number => typeof value === "number");
    const horizontalSeries =
      rowCount === 1 &&
      columnCount >= 2 &&
      horizontalValues.every((value): value is number => typeof value === "number");
    const verticalDateStep = verticalDateSeries
      ? verticalValues.at(-1)!.getTime() - verticalValues.at(-2)!.getTime()
      : 0;
    const horizontalDateStep = horizontalDateSeries
      ? horizontalValues.at(-1)!.getTime() - horizontalValues.at(-2)!.getTime()
      : 0;
    const verticalStep = verticalSeries
      ? Number(this.#cellOf(sheet, source.endRow, source.startColumn).value) -
        Number(this.#cellOf(sheet, source.endRow - 1, source.startColumn).value)
      : 0;
    const horizontalStep = horizontalSeries
      ? Number(this.#cellOf(sheet, source.startRow, source.endColumn).value) -
        Number(this.#cellOf(sheet, source.startRow, source.endColumn - 1).value)
      : 0;
    const rows = new Map<number, RowOptions>();
    for (const [index, row] of (sheet.rows ?? []).entries()) {
      const rowNumber = row.rowNumber ?? index + 1;
      if (!rows.has(rowNumber)) rows.set(rowNumber, row);
    }
    const updates: { row: number; column: number; after: CellOptions }[] = [];
    let masters: ReturnType<typeof sharedFormulaMasters> | undefined;
    const showFormulaError = () =>
      this.#showError(workbookText("Cannot fill a cell with an unsupported formula.", this));
    for (let row = startRow; row <= endRow; row += 1) {
      for (let column = startColumn; column <= endColumn; column += 1) {
        if (this.#contains(source, row, column)) continue;
        const sourceRow =
          source.startRow + ((((row - source.startRow) % rowCount) + rowCount) % rowCount);
        const sourceColumn =
          source.startColumn +
          ((((column - source.startColumn) % columnCount) + columnCount) % columnCount);
        const sourceReference = this.#referenceOf(sourceRow, sourceColumn);
        const sourceCell = rows
          .get(sourceRow)
          ?.cells?.find(
            (cell, index) =>
              (cell.reference ?? this.#referenceOf(sourceRow, index + 1)) === sourceReference,
          );
        const reference = this.#referenceOf(row, column);
        const after = sourceCell ? structuredClone(sourceCell) : { reference };
        after.reference = reference;
        const formula = after.formula;
        try {
          if (typeof formula === "object" && formula.type === "shared") {
            let origin = { row: sourceRow, column: sourceColumn, formula: formula.formula };
            if (!origin.formula) {
              masters ??= sharedFormulaMasters(rows);
              const master =
                formula.sharedIndex === undefined ? undefined : masters.get(formula.sharedIndex);
              if (!master) return showFormulaError();
              origin = master;
            }
            after.formula = shiftOfficeFormula(origin.formula, {
              rows: row - origin.row,
              columns: column - origin.column,
            });
          } else if (formula !== undefined) {
            after.formula = shiftFormula(formula, row - sourceRow, column - sourceColumn);
          }
        } catch (error) {
          if (error instanceof FormulaParseError) return showFormulaError();
          throw error;
        }
        if (
          verticalDateSeries &&
          column === source.startColumn &&
          row >= source.startRow + rowCount
        )
          after.value = new Date(
            verticalValues.at(-1)!.getTime() + verticalDateStep * (row - source.endRow),
          );
        else if (verticalDateSeries && column === source.startColumn && row < source.startRow)
          after.value = new Date(
            verticalValues[0]!.getTime() + verticalDateStep * (row - source.startRow),
          );
        else if (
          horizontalDateSeries &&
          row === source.startRow &&
          column >= source.startColumn + columnCount
        )
          after.value = new Date(
            horizontalValues.at(-1)!.getTime() + horizontalDateStep * (column - source.endColumn),
          );
        else if (horizontalDateSeries && row === source.startRow && column < source.startColumn)
          after.value = new Date(
            horizontalValues[0]!.getTime() + horizontalDateStep * (column - source.startColumn),
          );
        else if (
          verticalSeries &&
          column === source.startColumn &&
          row >= source.startRow + rowCount
        )
          after.value =
            Number(this.#cellOf(sheet, source.endRow, source.startColumn).value) +
            verticalStep * (row - source.endRow);
        else if (verticalSeries && column === source.startColumn && row < source.startRow)
          after.value =
            Number(this.#cellOf(sheet, source.startRow, source.startColumn).value) +
            verticalStep * (row - source.startRow);
        else if (
          horizontalSeries &&
          row === source.startRow &&
          column >= source.startColumn + columnCount
        )
          after.value =
            Number(this.#cellOf(sheet, source.startRow, source.endColumn).value) +
            horizontalStep * (column - source.endColumn);
        else if (horizontalSeries && row === source.startRow && column < source.startColumn)
          after.value =
            Number(this.#cellOf(sheet, source.startRow, source.startColumn).value) +
            horizontalStep * (column - source.startColumn);
        else if (verticalTextSeries && column === source.startColumn)
          after.value = textSeriesValue(
            verticalTextSeries,
            row < source.startRow
              ? verticalTextSeries.first + verticalTextSeries.step * (row - source.startRow)
              : verticalTextSeries.last + verticalTextSeries.step * (row - source.endRow),
          );
        else if (horizontalTextSeries && row === source.startRow)
          after.value = textSeriesValue(
            horizontalTextSeries,
            column < source.startColumn
              ? horizontalTextSeries.first +
                  horizontalTextSeries.step * (column - source.startColumn)
              : horizontalTextSeries.last + horizontalTextSeries.step * (column - source.endColumn),
          );
        updates.push({ row, column, after });
      }
    }
    const entries: CellChangeEntry[] = [];
    for (const { row, column, after } of updates) {
      const reference = after.reference!;
      let targetRow = rows.get(row);
      const existing = targetRow?.cells?.find(
        (cell, index) => (cell.reference ?? this.#referenceOf(row, index + 1)) === reference,
      );
      if (!existing && Object.keys(after).length === 1) continue;
      const rowsPresent = sheet.rows !== undefined;
      const rowCreated = targetRow === undefined;
      if (!targetRow) {
        targetRow = { rowNumber: row, cells: [] };
        (sheet.rows ??= []).push(targetRow);
        rows.set(row, targetRow);
      }
      const cellsPresent = !rowCreated && targetRow.cells !== undefined;
      const targetCell = existing ?? this.#newCell(sheet, targetRow, column, reference);
      if (!existing) (targetRow.cells ??= []).push(targetCell);
      const before = existing ? structuredClone(targetCell) : null;
      this.#restoreCell(targetCell, after);
      entries.push({
        sheet,
        row: targetRow,
        cell: targetCell,
        before,
        after: structuredClone(after),
        rowCreated,
        cellCreated: existing === undefined,
        rowsPresent,
        cellsPresent,
      });
    }
    if (entries.length === 0) return;
    const edit: CellChangesEdit = { kind: "cells", entries };
    if (selectResult) {
      const before = this.#captureSelection();
      const after = {
        ...before,
        end: {
          row: endRow,
          column: before.selected.column === endColumn ? startColumn : endColumn,
        },
        override: { startRow, endRow, startColumn, endColumn },
      };
      edit.selection = { sheet, before, after };
      this.#applySelection(after);
    }
    this.#history.push(edit);
    this.#redo = [];
    this.#recalculate(true);
    this.#render();
    this.#dispatch("docen:change");
  }

  #onCanvasPointerDown = (event: PointerEvent): void => {
    this.#clearEndMode();
    if (event.button === 2 || event.target === this.#activeEditor) return;
    this.#modifiedSelection = null;
    this.#headerSelection = null;
    if (event.button === 0 && this.#startFormulaReference(event)) return;
    const pickingOtherSheet = this.#formulaOrigin !== undefined;
    this.#commitFocusedFormula();
    if (pickingOtherSheet) return;
    const fillRange = this.#fillHandleAtPoint(event);
    if (fillRange) {
      if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
      this.#fillDrag = { range: fillRange, target: null };
      this.shadowRoot
        ?.querySelector<HTMLElement>('[data-role="canvas"]')
        ?.setPointerCapture(event.pointerId);
      event.preventDefault();
      return;
    }
    const resize = this.#resizeHandleAtPoint(event);
    if (resize) {
      if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
      const sheet = this.activeSheet;
      if (!sheet) return;
      this.#axisResize = {
        ...resize,
        origin: resize.axis === "column" ? event.clientX : event.clientY,
        before: structuredClone(sheet),
      };
      this.shadowRoot
        ?.querySelector<HTMLElement>('[data-role="canvas"]')
        ?.setPointerCapture(event.pointerId);
      event.preventDefault();
      return;
    }
    const header = this.#headerAtPoint(event);
    if (header) {
      if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
      const sheet = this.activeSheet;
      if (!sheet) return;
      const previousHeaderAnchor = this.#headerAnchor;
      if (header.kind === "corner") {
        this.#selected = { row: 1, column: 1 };
        this.#selectionEnd = { row: SHEET_BOUNDS.rows, column: SHEET_BOUNDS.columns };
        this.#headerAnchor = null;
        this.#additionalSelections = [];
      } else {
        const index =
          event.shiftKey && previousHeaderAnchor?.kind === header.kind
            ? previousHeaderAnchor.index
            : header.index;
        const anchor = this.#headerRange(header.kind, index);
        const end = this.#headerRange(header.kind, header.index);
        if (event.ctrlKey || event.metaKey) {
          this.#startModifiedSelection(sheet, anchor);
          this.#updateModifiedSelection(end);
        } else {
          this.#selected = { row: anchor.startRow, column: anchor.startColumn };
          this.#selectionEnd = { row: end.endRow, column: end.endColumn };
          this.#additionalSelections = [];
        }
        this.#headerAnchor = { kind: header.kind, index };
        this.#headerSelection = { kind: header.kind };
        const canvas = this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
        this.#stopSelectionAutoScroll();
        this.#draggingSelection = event.button === 0;
        canvas?.setPointerCapture?.(event.pointerId);
      }
      if (!this.#modifiedSelection) this.#updateSelection(false);
      this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]')?.focus();
      return;
    }
    const cell = this.#cellAtPoint(event);
    if (!cell) return;
    const hyperlink = this.#hyperlinkOf(cell);
    if (hyperlink && (event.ctrlKey || event.metaKey)) {
      event.preventDefault();
      this.#followHyperlink(hyperlink);
      return;
    }
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    this.#headerAnchor = null;
    const sheet = this.activeSheet;
    if (sheet && (event.ctrlKey || event.metaKey)) {
      this.#startModifiedSelection(sheet, this.#rangeAtCell(sheet, cell));
    } else {
      this.#additionalSelections = [];
      if (!event.shiftKey) this.#selected = this.#selectionOf(cell);
    }
    this.#stopSelectionAutoScroll();
    this.#draggingSelection = event.button === 0;
    if (this.#draggingSelection) {
      const canvas = this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
      if (canvas?.setPointerCapture && event.pointerId !== undefined) {
        try {
          canvas.setPointerCapture(event.pointerId);
        } catch {}
      }
    }
    this.#updateCellSelection(cell);
    this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]')?.focus();
  };

  #onCanvasPointerMove = (event: PointerEvent): void => {
    const reference = this.#formulaReference;
    if (reference?.pointerId !== undefined && reference.pointerId === event.pointerId) {
      const cell = this.#cellAtPoint(event);
      if (cell) this.#updateFormulaReference(reference, this.#selectionOf(cell));
      return;
    }
    if (this.#fillDrag) {
      this.#fillDrag.target = this.#cellAtPoint(event);
      return;
    }
    if (this.#axisResize) {
      const sheet = this.activeSheet;
      if (!sheet) return;
      const scale = this.#zoom / 100;
      const delta =
        ((this.#axisResize.axis === "column" ? event.clientX : event.clientY) -
          this.#axisResize.origin) /
        scale;
      const size =
        this.#axisResize.axis === "column"
          ? Math.max(MIN_COLUMN_SIZE, Math.min(MAX_COLUMN_SIZE, this.#axisResize.size + delta))
          : Math.max(MIN_ROW_SIZE, Math.min(MAX_ROW_SIZE, this.#axisResize.size + delta));
      if (this.#axisResize.axis === "column")
        this.#setColumnWidth(sheet, this.#axisResize.index, size);
      else this.#setRowHeight(sheet, this.#axisResize.index, size);
      this.#renderGrid(sheet);
      return;
    }
    if (this.#headerSelection) {
      this.#updateHeaderSelection(event);
      this.#scheduleSelectionAutoScroll(event);
      return;
    }
    const fillHandle = this.#fillHandleAtPoint(event);
    const resize = this.#resizeHandleAtPoint(event);
    const canvas = this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    if (canvas)
      canvas.style.cursor = fillHandle
        ? "crosshair"
        : resize?.axis === "column"
          ? "col-resize"
          : resize
            ? "row-resize"
            : "";
    if (!this.#draggingSelection || (event.buttons !== 1 && event.pointerType !== "touch")) return;
    this.#scheduleSelectionAutoScroll(event);
    const cell = this.#cellAtPoint(event);
    if (!cell) return;
    this.#updateCellSelection(cell);
  };

  #onCanvasPointerUp = (event: PointerEvent): void => {
    const reference = this.#formulaReference;
    if (reference?.pointerId !== undefined && reference.pointerId === event.pointerId) {
      reference.pointerId = undefined;
      return;
    }
    if (this.#fillDrag) {
      const fill = this.#fillDrag;
      this.#fillDrag = null;
      const canvas = this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
      if (canvas?.hasPointerCapture?.(event.pointerId))
        canvas.releasePointerCapture(event.pointerId);
      if (event.type === "pointerup") this.#fillSelection(fill);
      return;
    }
    if (this.#axisResize) {
      const resize = this.#axisResize;
      const sheet = this.activeSheet;
      this.#axisResize = null;
      const canvas = this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
      if (canvas) {
        canvas.style.cursor = "";
        if (canvas.hasPointerCapture?.(event.pointerId))
          canvas.releasePointerCapture?.(event.pointerId);
      }
      if (!sheet) return;
      const after = structuredClone(sheet);
      if (JSON.stringify(resize.before) === JSON.stringify(after)) return;
      this.#history.push({
        kind: "worksheet",
        sheet,
        before: resize.before,
        after,
        previousSelected: { ...this.#selected },
        nextSelected: { ...this.#selected },
      });
      this.#redo = [];
      this.#render();
      this.#dispatch("docen:change");
      return;
    }
    if (this.#headerSelection) {
      const canvas = this.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
      if (canvas?.hasPointerCapture?.(event.pointerId))
        canvas.releasePointerCapture(event.pointerId);
      this.#headerSelection = null;
    }
    this.#stopSelectionAutoScroll();
    this.#draggingSelection = false;
    this.#modifiedSelection = null;
  };

  #onCanvasDoubleClick = (event: MouseEvent): void => {
    if (event.target === this.#activeEditor || this.#formulaReference) return;
    const fillRange = this.#fillHandleAtPoint(event);
    if (fillRange) {
      this.#fillDownFromHandle(fillRange);
      return;
    }
    const resize = this.#resizeHandleAtPoint(event);
    if (resize) {
      this.#autoFitAxis(resize.axis, resize.index);
      return;
    }
    const cell = this.#cellAtPoint(event);
    if (!cell) return;
    this.#headerSelection = null;
    this.#selected = this.#selectionOf(cell);
    this.#selectionEnd = { ...this.#selected };
    this.#additionalSelections = [];
    this.#updateSelection();
    this.#startCellEdit();
    this.#setEditorCaretAtPoint(event.clientX, event.clientY);
  };

  #selectSheet(index: number): void {
    const sheet = this.#workbook?.worksheets?.[index];
    if (!sheet || (sheet.state !== undefined && sheet.state !== "visible")) return;
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    this.#activateSheet(index);
  }

  #activateSheet(index: number): void {
    this.#saveSheetScroll();
    this.#rememberSheetSelection();
    this.#endMode = false;
    this.#modifiedSelection = null;
    this.#headerSelection = null;
    this.#stopSelectionAutoScroll();
    this.#draggingSelection = false;
    this.#sheetIndex = index;
    this.#restoreSheetSelection();
    this.#syncViewFromSheet();
    this.#render();
  }

  #restoreSheetSelection(): void {
    const sheet = this.activeSheet;
    const remembered = sheet ? this.#sheetSelections.get(sheet) : undefined;
    const selection = sheet ? (remembered?.selection ?? readSheetSelection(sheet)) : undefined;
    this.#applySelection(selection);
    this.#initialSelection =
      remembered?.initial ?? `${this.#selectedReference()} ${this.#selectionReference()}`;
  }

  #applySelection(selection?: SheetSelection): void {
    this.#selected = selection ? { ...selection.selected } : { row: 1, column: 1 };
    this.#selectionEnd = selection ? { ...selection.end } : { ...this.#selected };
    this.#selectionOverride = selection?.override ? { ...selection.override } : null;
    this.#additionalSelections = structuredClone(selection?.additional ?? []);
  }

  #captureSelection(): SheetSelection {
    return structuredClone({
      selected: this.#selected,
      end: this.#selectionEnd,
      override: this.#selectionOverride,
      additional: this.#additionalSelections,
    });
  }

  #rememberSheetSelection(): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    const activeCell = this.#selectedReference();
    const references = this.#selectionReference();
    const key = `${activeCell} ${references}`;
    this.#sheetSelections.set(sheet, {
      selection: this.#captureSelection(),
      initial: this.#initialSelection,
      edited:
        key !== this.#initialSelection
          ? { activeCell, sqref: references.replaceAll(",", " ") }
          : undefined,
    });
  }

  #focusedFormulaEditor(): CellField | undefined {
    const field = this.shadowRoot?.activeElement;
    const editor = this.#activeEditor;
    if (field === editor) return editor;
    const formula = this.#formulaField();
    if (formula && field === formula) return formula;
  }

  #onSheetPointerDown = (event: Event): void => {
    if (!(event instanceof PointerEvent) || event.button !== 0) return;
    if (!(event.target instanceof HTMLElement) || !event.target.dataset.sheet) return;
    if (this.#focusedFormulaEditor()) event.preventDefault();
  };

  #pointToSheet(index: number): boolean {
    const field = this.#focusedFormulaEditor();
    const sheet = this.#workbook?.worksheets?.[index];
    if (!field || !sheet || (sheet.state !== undefined && sheet.state !== "visible")) return false;
    const reference = this.#formulaReferenceAtCaret(field, this.#selected);
    const formula = this.#formulaField();
    if (!reference || !formula) return false;
    if (index === this.#sheetIndex) return true;
    const start = field.selectionStart;
    const end = field.selectionEnd;
    this.#formulaOrigin ??= this.#sheetIndex;
    if (field !== formula) {
      formula.focus();
      formula.setSelectionRange(start ?? formula.value.length, end ?? formula.value.length);
    }
    this.#formulaReference = { ...reference, field: formula, pointerId: undefined };
    this.#activateSheet(index);
    return true;
  }

  #returnToFormulaOrigin(): void {
    const index = this.#formulaOrigin;
    if (index === undefined) return;
    this.#formulaOrigin = undefined;
    this.#formulaReference = undefined;
    this.#selectSheet(index);
  }

  #startFormulaReference(event: PointerEvent): boolean {
    const field = this.#focusedFormulaEditor();
    if (!field) return false;
    const cell = this.#cellAtPoint(event);
    if (!cell) return false;
    const anchor = this.#selectionOf(cell);
    const reference = this.#formulaReferenceAtCaret(field, anchor);
    if (!reference) return false;
    reference.anchor = anchor;
    reference.pointerId = event.pointerId;
    this.#formulaReference = reference;
    const canvas = this.#surface?.canvas;
    if (event.isTrusted && canvas?.setPointerCapture) canvas.setPointerCapture(event.pointerId);
    event.preventDefault();
    this.#updateFormulaReference(reference, anchor);
    return true;
  }

  #formulaReferenceAtCaret(
    field: CellField,
    anchor: { row: number; column: number },
  ): FormulaReference | undefined {
    if (!this.#formulaPointMode) return;
    const start = field.selectionStart ?? field.value.length;
    const end = field.selectionEnd ?? start;
    const previous = this.#formulaReference;
    if (
      previous?.field === field &&
      previous.value === field.value &&
      previous.end === start &&
      start === end
    )
      return previous;
    if (canInsertFormulaReference(field.value, start, end))
      return { field, start, end, anchor, focus: anchor, value: field.value };
  }

  #onFormulaReferenceKey(event: KeyboardEvent, field: CellField): boolean {
    if (!field.value.startsWith("=") || event.altKey || event.ctrlKey || event.metaKey)
      return false;
    if (event.key === "F2") {
      event.preventDefault();
      this.#formulaPointMode = !this.#formulaPointMode;
      return true;
    }
    let rowDelta = 0;
    let columnDelta = 0;
    switch (event.key) {
      case "ArrowUp":
        rowDelta = -1;
        break;
      case "ArrowDown":
        rowDelta = 1;
        break;
      case "ArrowLeft":
        columnDelta = -1;
        break;
      case "ArrowRight":
        columnDelta = 1;
        break;
      default:
        return false;
    }
    const reference = this.#formulaReferenceAtCaret(field, this.#selected);
    if (!reference || reference.pointerId !== undefined) return false;
    event.preventDefault();
    const continuingRange = reference.sheetIndex === this.#sheetIndex;
    const focus = this.#adjacentCell(
      continuingRange ? reference.focus : this.#selected,
      rowDelta,
      columnDelta,
    );
    if (!continuingRange || !event.shiftKey) reference.anchor = focus;
    this.#formulaReference = reference;
    this.#scrollCellIntoView(focus);
    this.#updateFormulaReference(reference, focus);
    return true;
  }

  #updateFormulaReference(
    reference: FormulaReference,
    cell: { row: number; column: number },
  ): void {
    if (reference.field.value !== reference.value) return;
    reference.focus = cell;
    const range = {
      startRow: Math.min(reference.anchor.row, cell.row),
      endRow: Math.max(reference.anchor.row, cell.row),
      startColumn: Math.min(reference.anchor.column, cell.column),
      endColumn: Math.max(reference.anchor.column, cell.column),
    };
    const first = this.#referenceOf(range.startRow, range.startColumn);
    const last = this.#referenceOf(range.endRow, range.endColumn);
    let value = first === last ? first : `${first}:${last}`;
    if (this.#formulaOrigin !== undefined && this.#formulaOrigin !== this.#sheetIndex) {
      const name = this.activeSheet?.name ?? `Sheet${this.#sheetIndex + 1}`;
      value = `'${name.replaceAll("'", "''")}'!${value}`;
    }
    if (reference.range && reference.field.value.slice(reference.start, reference.end) === value)
      return;
    reference.value =
      reference.value.slice(0, reference.start) + value + reference.value.slice(reference.end);
    reference.field.value = reference.value;
    reference.end = reference.start + value.length;
    reference.field.setSelectionRange(reference.end, reference.end);
    reference.range = range;
    reference.sheetIndex = this.#sheetIndex;
    if (reference.field === this.#activeEditor) this.#syncCellDraft(reference.value);
    this.#renderGrid(this.activeSheet);
  }

  #clearFormulaReference = (): void => {
    if (!this.#formulaReference) return;
    this.#formulaReference = undefined;
    this.#renderGrid(this.activeSheet);
  };

  #addSheet(index = this.#workbook?.worksheets?.length ?? 0): void {
    if (this.#workbook?.workbookProtection?.lockStructure) {
      this.#showError(
        workbookText("Cannot insert a sheet while the workbook structure is protected.", this),
      );
      return;
    }
    const previousWorkbook = this.#workbook;
    const worksheetsPresent = previousWorkbook?.worksheets !== undefined;
    const previousSheetIndex = this.#sheetIndex;
    this.#saveSheetScroll();
    this.#rememberSheetSelection();
    if (!this.#workbook) this.#workbook = { worksheets: [] };
    const workbook = this.#workbook;
    const worksheets = (this.#workbook.worksheets ??= []);
    const { sheet, tab } = prepareSheetInsertion(workbook, index);
    updateSheetIndices(workbook, sheet, tab, true);
    worksheets.splice(index, 0, sheet);
    this.#sheetIndex = index;
    this.#restoreSheetSelection();
    this.#syncViewFromSheet();
    this.#history.push({
      kind: "sheet",
      workbook,
      previousWorkbook,
      worksheetsPresent,
      sheet,
      index,
      tab,
      previousSheetIndex,
    });
    this.#redo = [];
    this.#render();
    this.#dispatch("docen:change");
  }

  #startCellEdit(initialValue?: string): void {
    if (this.#activeEditor) return;
    const sheet = this.activeSheet;
    if (!sheet) return;
    if (this.#rejectLockedEdit(sheet, [this.#activeCellRange()])) return;
    const canvas = this.#surface?.canvas;
    if (!canvas) return;
    const cell = this.#cellOf(sheet, this.#selected.row, this.#selected.column);
    const value = initialValue ?? this.#entryOf(cell);
    const style = this.#styleOf(cell, sheet, this.#selected.row, this.#selected.column);
    this.#cellInput = new CellInput(
      canvas,
      {
        reference: this.#selectedReference(),
        value,
        wrap: style?.alignment?.wrapText ?? false,
        alignment: cellTextAlign(cell, style, true),
        font: {
          fontSize: ptToPx(style?.font?.size ?? 11),
          fontFamily: style?.font?.font ?? "Arial",
          fontWeight: style?.font?.bold ? "bold" : "normal",
          fontStyle: style?.font?.italic ? "italic" : "normal",
          fill: this.#textColorOf(style),
        },
      },
      this.#syncCellDraft,
    );
    this.#syncCellDraft();
    this.#positionCellEditor(this.#cellInput.field);
    this.#cellInput.focus();
  }

  #setEditorCaretAtPoint(clientX: number, clientY: number): void {
    const input = this.#cellInput;
    const sheet = this.activeSheet;
    if (!input || !sheet) return;
    const cell = this.#cellOf(sheet, this.#selected.row, this.#selected.column);
    const style = this.#styleOf(cell, sheet, this.#selected.row, this.#selected.column);
    const value = input.field.value;
    const richText = richTextOf(cell);
    const runs =
      richText?.runs?.length && richText.runs.map((run) => run.text).join("") === value
        ? richText.runs
        : [{ text: value }];
    input.caretAtPoint(clientX, clientY, this.#zoom / 100, style?.alignment?.vertical, runs);
  }

  #positionCellEditor(input: CellField): void {
    if (this.#activeEditor !== input) return;
    const sheet = this.activeSheet;
    const surface = this.#surface;
    if (!sheet || !surface) return;
    const metrics = this.#metricsOf(sheet);
    const scale = this.#zoom / 100;
    const viewport = surface.viewport(metrics, frozenPaneOf(sheet, SHEET_BOUNDS), scale);
    const physicalScrollX = surface.grid.scrollLeft / scale;
    const physicalScrollY = surface.grid.scrollTop / scale;
    const range = this.#mergeContaining(sheet, this.#selected.row, this.#selected.column);
    const width = range
      ? metrics.rangeWidth(range.startColumn, range.endColumn)
      : metrics.columnWidth(this.#selected.column);
    const height = range
      ? metrics.rangeHeight(range.startRow, range.endRow)
      : metrics.rowHeight(this.#selected.row);
    input.style.left = `${viewport.columnX(this.#selected.column) + physicalScrollX}px`;
    input.style.top = `${viewport.rowY(this.#selected.row) + physicalScrollY}px`;
    input.style.width = `${width}px`;
    input.style.height = `${height}px`;
  }

  #commitCellEdit(input: CellField): void {
    if (this.#activeEditor !== input) return;
    this.#writeCell(input.value);
  }

  #discardCellEdit(): void {
    this.#cellInput?.destroy();
    this.#cellInput = undefined;
    this.#formulaPointMode = true;
    this.#clearFormulaReference();
  }

  #copyCells(cut: boolean): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    const ranges = [this.#selectionRange(), ...this.#additionalSelections];
    if (cut && this.#rejectLockedEdit(sheet, ranges)) return;
    if (cut && ranges.some((range) => this.#hasArrayFormulaFollower(sheet, range))) {
      this.#rejectArrayFormulaEdit();
      return;
    }
    const bounds = ranges.reduce((bounds, current) => ({
      startRow: Math.min(bounds.startRow, current.startRow),
      endRow: Math.max(bounds.endRow, current.endRow),
      startColumn: Math.min(bounds.startColumn, current.startColumn),
      endColumn: Math.max(bounds.endColumn, current.endColumn),
    }));
    const compactable = ranges.every(
      (range) =>
        range.endRow - range.startRow + 1 <= 10_000 &&
        range.endColumn - range.startColumn + 1 <= 10_000,
    );
    const rows = compactable ? this.#selectionAxis(ranges, "row") : [];
    const columns = compactable ? this.#selectionAxis(ranges, "column") : [];
    const compact =
      compactable &&
      rows.length * columns.length <= 10_000 &&
      this.#completeSelection(ranges, rows, columns);
    const range = compact
      ? { startRow: 1, endRow: rows.length, startColumn: 1, endColumn: columns.length }
      : bounds;
    const rowOffsets = new Map(rows.map((row, index) => [row, index]));
    const columnOffsets = new Map(columns.map((column, index) => [column, index]));
    const cells: WorkbookClipboardCell[] = [];
    if (compact) {
      for (const row of rows) {
        for (const column of columns) {
          const cell = this.#findCell(sheet, row, column);
          cells.push({
            rowOffset: rowOffsets.get(row) ?? 0,
            columnOffset: columnOffsets.get(column) ?? 0,
            sourceRow: row,
            sourceColumn: column,
            cell: structuredClone(cell ?? { reference: this.#referenceOf(row, column) }),
          });
        }
      }
    } else {
      for (const [rowIndex, row] of (sheet.rows ?? []).entries()) {
        const rowNumber = row.rowNumber ?? rowIndex + 1;
        if (rowNumber < bounds.startRow || rowNumber > bounds.endRow) continue;
        for (const [cellIndex, cell] of (row.cells ?? []).entries()) {
          const reference = cell.reference ?? this.#referenceOf(rowNumber, cellIndex + 1);
          const position = parseA1Cell(reference);
          if (!position) continue;
          if (!ranges.some((selected) => this.#contains(selected, position.row, position.col)))
            continue;
          cells.push({
            rowOffset: position.row - bounds.startRow,
            columnOffset: position.col - bounds.startColumn,
            sourceRow: position.row,
            sourceColumn: position.col,
            cell: structuredClone(cell),
          });
        }
      }
    }
    const text = this.#clipboardTextOf(
      ranges,
      sheet,
      compact ? rows : undefined,
      compact ? columns : undefined,
    );
    this.#clipboard = {
      range,
      cells,
      source: "cells",
      cut: cut
        ? {
            sheet,
            areas: ranges.map((selection) => ({
              ...selection,
              rowOffset: compact
                ? rowOffsets.get(selection.startRow)!
                : selection.startRow - bounds.startRow,
              columnOffset: compact
                ? columnOffsets.get(selection.startColumn)!
                : selection.startColumn - bounds.startColumn,
            })),
          }
        : undefined,
    };
    const writeText =
      typeof navigator !== "undefined" && typeof navigator.clipboard?.writeText === "function"
        ? navigator.clipboard.writeText.bind(navigator.clipboard)
        : undefined;
    if (text && writeText) {
      try {
        void writeText(text).catch(() => undefined);
      } catch {
        // The browser can deny clipboard access before returning a promise.
      }
    }
  }

  #selectionAxis(ranges: readonly CellRange[], axis: "row" | "column"): number[] {
    const values = new Set<number>();
    for (const range of ranges) {
      const start = axis === "row" ? range.startRow : range.startColumn;
      const end = axis === "row" ? range.endRow : range.endColumn;
      for (let value = start; value <= end; value += 1) values.add(value);
    }
    return [...values].sort((left, right) => left - right);
  }

  #completeSelection(
    ranges: readonly CellRange[],
    rows: readonly number[],
    columns: readonly number[],
  ): boolean {
    return rows.every((row) =>
      columns.every((column) => ranges.some((range) => this.#contains(range, row, column))),
    );
  }

  async #pasteCells(mode: "all" | "values" | "formulas"): Promise<void> {
    if (!this.activeSheet) return;
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    const clipboard = this.#clipboard ?? (await this.#readClipboard());
    if (!clipboard) return;
    this.#applyClipboard(clipboard, mode);
  }

  async #readClipboard(): Promise<WorkbookClipboard | null> {
    if (typeof navigator === "undefined" || !navigator.clipboard?.readText) return null;
    let text: string;
    try {
      text = await navigator.clipboard.readText();
    } catch {
      return null;
    }
    return this.#clipboardFromText(text);
  }

  #clipboardFromText(text: string): WorkbookClipboard | null {
    if (text.length === 0) return null;
    const rows = parseClipboardTsv(text);
    if (rows.length === 0) return null;
    const cells: WorkbookClipboardCell[] = [];
    for (const [rowIndex, row] of rows.entries()) {
      for (const [columnIndex, value] of row.entries()) {
        const cell: CellOptions = {
          reference: this.#referenceOf(rowIndex + 1, columnIndex + 1),
        };
        this.#applyEntry(cell, value);
        cells.push({
          rowOffset: rowIndex,
          columnOffset: columnIndex,
          sourceRow: rowIndex + 1,
          sourceColumn: columnIndex + 1,
          cell,
        });
      }
    }
    return {
      range: {
        startRow: 1,
        endRow: rows.length,
        startColumn: 1,
        endColumn: Math.max(...rows.map((row) => row.length)),
      },
      cells,
      source: "text",
    };
  }

  #applyClipboard(clipboard: WorkbookClipboard, mode: "all" | "values" | "formulas"): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    const target = this.#selectionRange();
    const cutFrom = clipboard.cut?.sheet;
    if (
      cutFrom &&
      (target.startRow + clipboard.range.endRow - clipboard.range.startRow > MAX_ROWS ||
        target.startColumn + clipboard.range.endColumn - clipboard.range.startColumn > MAX_COLUMNS)
    ) {
      this.#showError(workbookText("The cut range does not fit at this destination.", this));
      return;
    }
    const destination = {
      ...target,
      endRow: Math.min(
        MAX_ROWS,
        target.startRow + clipboard.range.endRow - clipboard.range.startRow,
      ),
      endColumn: Math.min(
        MAX_COLUMNS,
        target.startColumn + clipboard.range.endColumn - clipboard.range.startColumn,
      ),
    };
    if (this.#rejectLockedEdit(sheet, [destination])) return;
    if (this.#hasArrayFormulaFollower(sheet, destination)) {
      this.#rejectArrayFormulaEdit();
      return;
    }
    const entries: CellChangeEntry[] = [];
    const bounds = SHEET_BOUNDS;
    let items = clipboard.cells;
    const names: NonNullable<CellChangesEdit["names"]> = [];
    if (cutFrom && clipboard.cut && this.#workbook) {
      const sheets = this.#workbook.worksheets ?? [];
      const sourceName = cutFrom.name ?? `Sheet${sheets.indexOf(cutFrom) + 1}`;
      const targetName = sheet.name ?? `Sheet${sheets.indexOf(sheet) + 1}`;
      const areas = clipboard.cut.areas;
      const moveFormula = (formula: string, formulaSheet: string, moved: boolean) =>
        moveFormulaReferences(
          formula,
          formulaSheet,
          moved,
          sourceName,
          targetName,
          { row: target.startRow, column: target.startColumn },
          areas,
        );
      const rewrite = (cell: CellOptions, formulaSheet: string, moved: boolean): CellOptions => {
        if (!cell.formula) return cell;
        const formula = typeof cell.formula === "string" ? cell.formula : cell.formula.formula;
        if (!formula) return cell;
        const next = moveFormula(formula, formulaSheet, moved);
        if (formula === next) return cell;
        return {
          ...cell,
          formula: typeof cell.formula === "string" ? next : { ...cell.formula, formula: next },
        };
      };
      const dependents: CellChangeEntry[] = [];
      for (const [index, owner] of sheets.entries()) {
        for (const row of owner.rows ?? [])
          for (const cell of row.cells ?? []) {
            const after = rewrite(cell, owner.name ?? `Sheet${index + 1}`, false);
            if (after !== cell)
              dependents.push({
                sheet: owner,
                row,
                cell,
                before: structuredClone(cell),
                after: structuredClone(after),
                rowCreated: false,
                cellCreated: false,
                rowsPresent: true,
                cellsPresent: true,
              });
          }
      }
      items = items.map((item) => ({ ...item, cell: rewrite(item.cell, sourceName, true) }));
      const definitions = this.#workbook.definedNames ?? [];
      for (const [index, name] of definitions.entries()) {
        if (!name.value) continue;
        const scope =
          name.localSheetId === undefined
            ? ""
            : (this.#workbook.sheetDefinitions?.[name.localSheetId]?.name ??
              sheets[name.localSheetId]?.name ??
              `Sheet${name.localSheetId + 1}`);
        const after = moveFormula(name.value, scope, false);
        if (after !== name.value) names.push({ index, before: name.value, after });
      }
      for (const change of names) definitions[change.index]!.value = change.after;
      for (const entry of dependents) {
        this.#restoreCell(entry.cell, entry.after);
        entries.push(entry);
      }
      for (const item of clipboard.cells) {
        const cell = this.#findCell(cutFrom, item.sourceRow, item.sourceColumn);
        if (!cell) continue;
        const row = cutFrom.rows!.find(
          (row, index) => (row.rowNumber ?? index + 1) === item.sourceRow,
        )!;
        const after: CellOptions = {
          reference: this.#referenceOf(item.sourceRow, item.sourceColumn),
        };
        entries.push({
          sheet: cutFrom,
          row,
          cell,
          before: structuredClone(cell),
          after,
          rowCreated: false,
          cellCreated: false,
          rowsPresent: true,
          cellsPresent: true,
        });
        this.#restoreCell(cell, after);
      }
      mode = "all";
      this.#clipboard = null;
    }
    for (const item of items) {
      const row = target.startRow + item.rowOffset;
      const column = target.startColumn + item.columnOffset;
      const rowDelta = row - item.sourceRow;
      const columnDelta = column - item.sourceColumn;
      if (row > bounds.rows || column > bounds.columns) continue;
      const reference = this.#referenceOf(row, column);
      const source = item.cell;
      const existing = this.#findCell(sheet, row, column);
      const after =
        mode === "all" && clipboard.source === "cells"
          ? ({ reference } satisfies CellOptions)
          : existing
            ? structuredClone(existing)
            : { reference };
      this.#clearCellValue(after);
      if (mode === "all") {
        Object.assign(after, structuredClone(source));
        after.reference = reference;
        if (after.formula !== undefined && clipboard.source === "cells" && !cutFrom)
          after.formula = shiftFormula(after.formula, rowDelta, columnDelta);
      } else if (mode === "values" && source.value !== undefined) {
        after.value = structuredClone(source.value);
      } else if (mode === "formulas" && source.formula !== undefined) {
        after.formula =
          clipboard.source === "text"
            ? source.formula
            : shiftFormula(source.formula, rowDelta, columnDelta);
      }
      after.reference = reference;
      if (!existing && Object.keys(after).length === 1) continue;
      const rowsPresent = sheet.rows !== undefined;
      const rowIndex = (sheet.rows ?? []).findIndex(
        (item, index) => (item.rowNumber ?? index + 1) === row,
      );
      const rowCreated = rowIndex < 0;
      const cellsPresent = rowIndex >= 0 && sheet.rows![rowIndex]!.cells !== undefined;
      const targetCell = existing ?? this.#cellAt(sheet, row, column);
      const targetRow = sheet.rows!.find((item, index) => (item.rowNumber ?? index + 1) === row);
      if (!targetRow) continue;
      const before = existing ? structuredClone(targetCell) : null;
      this.#restoreCell(targetCell, after);
      entries.push({
        sheet,
        row: targetRow,
        cell: targetCell,
        before,
        after: structuredClone(after),
        rowCreated,
        cellCreated: existing === undefined,
        rowsPresent,
        cellsPresent,
      });
    }
    if (entries.length === 0 && names.length === 0) return;
    this.#history.push({ kind: "cells", entries, names });
    this.#redo = [];
    this.#recalculate(true);
    this.#render();
    this.#dispatch("docen:change");
  }

  #mergeSelectedCells(mode: "merge" | "center" | "unmerge"): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    const selected = this.#selectionRange();
    const containing = this.#mergeContaining(sheet, this.#selected.row, this.#selected.column);
    if (
      mode === "center" &&
      containing &&
      (this.#sameRange(containing, selected) || this.#sameRange(selected, this.#activeCellRange()))
    )
      mode = "unmerge";
    const range = mode === "unmerge" && containing ? containing : selected;
    if (this.#rejectLockedEdit(sheet, [range])) return;
    if (mode !== "unmerge" && this.#hasArrayFormulaFollower(sheet, range)) {
      this.#rejectArrayFormulaEdit();
      return;
    }
    const reference = `${this.#referenceOf(range.startRow, range.startColumn)}:${this.#referenceOf(range.endRow, range.endColumn)}`;
    const before = structuredClone(sheet);

    if (mode === "unmerge") {
      const merges = sheet.mergeCells ?? [];
      const next = merges.filter((merge) => merge.ref !== reference);
      if (next.length === merges.length) return;
      sheet.mergeCells = next;
      if (next.length === 0) delete sheet.mergeCells;
    } else {
      if (range.startRow === range.endRow && range.startColumn === range.endColumn) return;
      const merges = sheet.mergeCells ?? [];
      if (merges.some((merge) => this.#rangesOverlap(parseCellRange(merge.ref), range))) return;
      const discarded = this.#existingCellsInRange(sheet, range).filter((coordinate) => {
        if (coordinate.row === range.startRow && coordinate.column === range.startColumn)
          return false;
        const cell = this.#findCell(sheet, coordinate.row, coordinate.column);
        return cell !== undefined && this.#entryOf(cell).trim() !== "";
      });
      if (
        discarded.length > 0 &&
        !window.confirm("Only the upper-left cell's content will be kept. Merge anyway?")
      )
        return;
      for (const coordinate of this.#existingCellsInRange(sheet, range)) {
        if (coordinate.row === range.startRow && coordinate.column === range.startColumn) continue;
        const cell = this.#findCell(sheet, coordinate.row, coordinate.column);
        if (cell) this.#clearCellValue(cell);
      }
      sheet.mergeCells = [...merges, { ref: reference }];
      if (mode === "center") {
        const anchor = this.#cellAt(sheet, range.startRow, range.startColumn);
        const style = this.#styleOf(anchor, sheet, range.startRow, range.startColumn);
        anchor.style = { ...style, alignment: { ...style?.alignment, horizontal: "center" } };
      }
    }

    const after = structuredClone(sheet);
    this.#history.push({
      kind: "worksheet",
      sheet,
      before,
      after,
      previousSelected: { ...this.#selected },
      nextSelected: { ...this.#selected },
    });
    this.#redo = [];
    this.#render();
    this.#dispatch("docen:change");
  }

  #insertTable(): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    const selected = this.#selectionRange();
    const range =
      selected.startRow === selected.endRow && selected.startColumn === selected.endColumn
        ? this.#usedRangeContaining(sheet, this.#selected)
        : selected;
    if (!range) return;
    const reference = `${this.#referenceOf(range.startRow, range.startColumn)}:${this.#referenceOf(range.endRow, range.endColumn)}`;
    const tables = sheet.tables ?? [];
    if (
      tables.some(
        (table) =>
          parseCellRange(table.ref) && this.#rangesOverlap(parseCellRange(table.ref), range),
      )
    )
      return;
    const existingIds = (this.#workbook?.worksheets ?? [])
      .flatMap((worksheet) => worksheet.tables ?? [])
      .map((table) => table.id ?? 0);
    const existingNames = new Set(
      (this.#workbook?.worksheets ?? [])
        .flatMap((worksheet) => worksheet.tables ?? [])
        .flatMap((table) => [table.name, table.displayName])
        .filter((name): name is string => Boolean(name))
        .map((name) => name.toLocaleLowerCase()),
    );
    let tableIndex = 1;
    while (existingNames.has(`table${tableIndex}`.toLocaleLowerCase())) tableIndex += 1;
    const name = `Table${tableIndex}`;
    const columnNames = new Set<string>();
    const columns = Array.from(
      { length: range.endColumn - range.startColumn + 1 },
      (_, index): TableOptions["columns"][number] => {
        const column = range.startColumn + index;
        const value = this.#entryOf(this.#cellOf(sheet, range.startRow, column)).trim();
        const base = value || `Column${index + 1}`;
        let columnName = base;
        let suffix = 2;
        while (columnNames.has(columnName)) {
          columnName = `${base}${suffix}`;
          suffix += 1;
        }
        columnNames.add(columnName);
        return { id: index + 1, name: columnName };
      },
    );
    const table: TableOptions = {
      id: Math.max(0, ...existingIds) + 1,
      name,
      displayName: name,
      ref: reference,
      columns,
      autoFilter: reference,
      style: { name: "TableStyleMedium2", showRowStripes: true },
    };
    const before = structuredClone(sheet);
    sheet.tables = [...tables, table];
    const after = structuredClone(sheet);
    this.#history.push({
      kind: "worksheet",
      sheet,
      before,
      after,
      previousSelected: { ...this.#selected },
      nextSelected: { ...this.#selected },
    });
    this.#redo = [];
    this.#render();
    this.#dispatch("docen:change");
  }

  #filterMenuItems(): { text: string; value: string }[] {
    const sheet = this.activeSheet;
    if (!sheet) return [];
    const range = filterRangeOf(sheet.autoFilter);
    const items = [
      { text: sheet.autoFilter ? "Turn off filter" : "Turn on filter", value: "toggle" },
      { text: "Clear filters", value: "clear" },
    ];
    if (
      !range ||
      this.#selected.column < range.startColumn ||
      this.#selected.column > range.endColumn
    )
      return items;
    const columnId = this.#selected.column - range.startColumn;
    const filter = typeof sheet.autoFilter === "string" ? undefined : sheet.autoFilter;
    const columnFilter = filter?.columns?.find((column) => column.colId === columnId);
    const selectedValues = columnFilter?.filters
      ? new Set(columnFilter.filters.values ?? [])
      : null;
    const { values, hasBlank } = this.#filterValuesOf(sheet, range, this.#selected.column);
    if (hasBlank) values.add("");
    for (const value of [...values].sort((left, right) => left.localeCompare(right))) {
      const selected =
        value === ""
          ? selectedValues === null || columnFilter?.filters?.blank === true
          : selectedValues === null || selectedValues.has(value);
      items.push({
        text: `${selected ? "✓ " : ""}${value || "(Blanks)"}`,
        value: `value:${encodeURIComponent(value)}`,
      });
    }
    return items;
  }

  #applyFilterCommand(command: string): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    if (command === "toggle") {
      if (sheet.autoFilter) {
        this.#updateAutoFilter(sheet, undefined);
        return;
      }
      const selection = this.#selectionRange();
      const range =
        selection.startRow === selection.endRow && selection.startColumn === selection.endColumn
          ? this.#usedRangeContaining(sheet, this.#selected)
          : selection;
      if (!range || range.startRow === range.endRow) return;
      this.#updateAutoFilter(sheet, {
        ref: `${this.#referenceOf(range.startRow, range.startColumn)}:${this.#referenceOf(range.endRow, range.endColumn)}`,
      });
      return;
    }
    if (command === "clear") {
      const filter = sheet.autoFilter;
      if (typeof filter === "string" || !filter?.columns?.length) return;
      this.#updateAutoFilter(sheet, { ...filter, columns: [] });
      return;
    }
    if (!command.startsWith("value:") || !sheet.autoFilter) return;
    const range = filterRangeOf(sheet.autoFilter);
    if (
      !range ||
      this.#selected.column < range.startColumn ||
      this.#selected.column > range.endColumn
    )
      return;
    let value: string;
    try {
      value = decodeURIComponent(command.slice("value:".length));
    } catch {
      return;
    }
    const filter: AutoFilterOptions =
      typeof sheet.autoFilter === "string"
        ? { ref: sheet.autoFilter }
        : structuredClone(sheet.autoFilter);
    const columnId = this.#selected.column - range.startColumn;
    const columns = filter.columns ?? [];
    const existingIndex = columns.findIndex((column) => column.colId === columnId);
    const existing = existingIndex < 0 ? undefined : columns[existingIndex];
    const { values: allValues, hasBlank } = this.#filterValuesOf(
      sheet,
      range,
      this.#selected.column,
    );
    if (hasBlank) allValues.add("");
    const selectedValues = existing?.filters
      ? new Set(existing.filters.values ?? [])
      : new Set(allValues);
    let blankSelected = existing?.filters ? existing.filters.blank === true : hasBlank;
    if (value === "") blankSelected = !blankSelected;
    else if (selectedValues.has(value)) selectedValues.delete(value);
    else selectedValues.add(value);
    const allSelected =
      blankSelected === hasBlank &&
      selectedValues.size === allValues.size &&
      [...allValues].every((current) => selectedValues.has(current));
    if (allSelected) {
      if (existingIndex >= 0) columns.splice(existingIndex, 1);
    } else {
      const next: FilterColumnOptions = {
        ...(existing ?? { colId: columnId }),
        filters: {
          values: [...selectedValues].filter(Boolean),
          ...(blankSelected ? { blank: true } : {}),
        },
      };
      if (existingIndex < 0) columns.push(next);
      else columns[existingIndex] = next;
    }
    this.#updateAutoFilter(sheet, { ...filter, columns });
  }

  #updateAutoFilter(
    sheet: WorksheetOptions,
    autoFilter: string | AutoFilterOptions | undefined,
  ): void {
    const before = structuredClone(sheet);
    if (autoFilter === undefined) delete sheet.autoFilter;
    else sheet.autoFilter = autoFilter;
    const after = structuredClone(sheet);
    if (JSON.stringify(before) === JSON.stringify(after)) return;
    this.#history.push({
      kind: "worksheet",
      sheet,
      before,
      after,
      previousSelected: { ...this.#selected },
      nextSelected: { ...this.#selected },
    });
    this.#redo = [];
    this.#render();
    this.#dispatch("docen:change");
  }

  #filterValuesOf(
    sheet: WorksheetOptions,
    range: CellRange,
    column: number,
  ): { values: Set<string>; hasBlank: boolean } {
    const firstDataRow = range.startRow + 1;
    const rows = (sheet.rows ?? []).flatMap((row, index) => {
      const rowNumber = row.rowNumber ?? index + 1;
      return rowNumber >= firstDataRow && rowNumber <= range.endRow ? [rowNumber] : [];
    });
    const values = new Set<string>();
    let hasBlank = new Set(rows).size < Math.max(0, range.endRow - firstDataRow + 1);
    for (const row of new Set(rows)) {
      const value = this.#displayOf(this.#cellOf(sheet, row, column)).trim();
      if (value) values.add(value);
      else hasBlank = true;
    }
    return { values, hasBlank };
  }

  #filteredRowRanges(sheet: WorksheetOptions, maxRows: number): AxisOverride[] {
    const filter = sheet.autoFilter;
    if (!filter || typeof filter === "string") return [];
    const range = filterRangeOf(filter);
    const columns = (filter.columns ?? []).filter((column) => column.filters !== undefined);
    if (!range || columns.length === 0) return [];
    const start = Math.max(1, range.startRow + 1);
    const end = Math.min(maxRows, range.endRow);
    if (start > end) return [];
    const matches = (rowNumber: number): boolean =>
      columns.every((column) => {
        const columnNumber = range.startColumn + column.colId;
        const value = this.#displayOf(this.#cellOf(sheet, rowNumber, columnNumber)).trim();
        const values = column.filters?.values ?? [];
        return value === "" ? column.filters?.blank === true : values.includes(value);
      });
    const blankRowMatches = columns.every((column) => column.filters?.blank === true);
    const rows = [
      ...new Set(
        (sheet.rows ?? [])
          .map((row, index) => row.rowNumber ?? index + 1)
          .filter((row) => row >= start && row <= end),
      ),
    ].sort((left, right) => left - right);
    if (blankRowMatches)
      return rows.filter((row) => !matches(row)).map((row) => ({ start: row, end: row, size: 0 }));
    const visibleRows = rows.filter(matches);
    const hidden: AxisOverride[] = [];
    let next = start;
    for (const row of visibleRows) {
      if (next < row) hidden.push({ start: next, end: row - 1, size: 0 });
      next = row + 1;
    }
    if (next <= end) hidden.push({ start: next, end, size: 0 });
    return hidden;
  }

  #insertFunction(value: string): void {
    const name = value.trim().toUpperCase();
    if (!FORMULA_FUNCTION_NAMES.has(name)) return;
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    this.#startCellEdit(`=${name}(`);
  }

  #sortSelected(direction: "ascending" | "descending"): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    const selection = this.#selectionRange();
    const sortColumn = this.#selected.column;
    const selected =
      selection.startColumn === selection.endColumn
        ? (this.#usedRangeContaining(sheet, this.#selected) ?? selection)
        : selection;
    if (selected.startRow === selected.endRow) return;
    const reference = `${this.#referenceOf(selected.startRow, selected.startColumn)}:${this.#referenceOf(selected.endRow, selected.endColumn)}`;
    const table = (sheet.tables ?? []).find((item) => item.ref === reference);
    const hasHeader = table ? table.headerRowCount !== 0 : selected.startRow === 1;
    const dataStart = hasHeader ? selected.startRow + 1 : selected.startRow;
    if (dataStart > selected.endRow) return;
    const rowOf = (rowNumber: number): RowOptions | undefined =>
      sheet.rows?.find((row, index) => (row.rowNumber ?? index + 1) === rowNumber);
    const sourceRows = Array.from({ length: selected.endRow - dataStart + 1 }, (_, index) => {
      const rowNumber = dataStart + index;
      const row = rowOf(rowNumber);
      const cells = (row?.cells ?? []).flatMap((cell, cellIndex) => {
        const parsed = cell.reference
          ? parseA1Cell(cell.reference)
          : { row: rowNumber, col: cellIndex + 1 };
        return parsed && parsed.col >= selected.startColumn && parsed.col <= selected.endColumn
          ? [{ column: parsed.col, cell: structuredClone(cell) }]
          : [];
      });
      return { rowNumber, row, cells };
    });
    const valueOf = (row: (typeof sourceRows)[number]): number | string => {
      const cell = row.cells.find((item) => item.column === sortColumn)?.cell;
      if (typeof cell?.value === "number") return cell.value;
      return this.#displayOf(cell ?? this.#cellOf(sheet, row.rowNumber, sortColumn))
        .trim()
        .toLocaleLowerCase();
    };
    const sortedRows = [...sourceRows].sort((left, right) => {
      const leftValue = valueOf(left);
      const rightValue = valueOf(right);
      if (leftValue === "" && rightValue !== "") return 1;
      if (rightValue === "" && leftValue !== "") return -1;
      if (typeof leftValue === "number" && typeof rightValue === "number")
        return direction === "ascending" ? leftValue - rightValue : rightValue - leftValue;
      if (typeof leftValue === "number") return direction === "ascending" ? -1 : 1;
      if (typeof rightValue === "number") return direction === "ascending" ? 1 : -1;
      const result = leftValue.localeCompare(rightValue);
      return direction === "ascending" ? result : -result;
    });
    const targetRows = new Map(sortedRows.map((row, index) => [row.rowNumber, dataStart + index]));
    const before = structuredClone(sheet);
    for (const [index, target] of sortedRows.entries()) {
      const targetRowNumber = dataStart + index;
      const targetRow =
        rowOf(targetRowNumber) ??
        (() => {
          const created: RowOptions = { rowNumber: targetRowNumber, cells: [] };
          (sheet.rows ??= []).push(created);
          return created;
        })();
      const outside = (targetRow.cells ?? []).filter((cell, cellIndex) => {
        const parsed = cell.reference
          ? parseA1Cell(cell.reference)
          : { row: targetRowNumber, col: cellIndex + 1 };
        return !parsed || parsed.col < selected.startColumn || parsed.col > selected.endColumn;
      });
      const moved = target.cells.map(({ column, cell }) => {
        cell.reference = this.#referenceOf(targetRowNumber, column);
        if (cell.formula !== undefined)
          cell.formula = shiftFormula(cell.formula, targetRowNumber - target.rowNumber, 0);
        return cell;
      });
      targetRow.cells = [...outside, ...moved];
      if (targetRow.cells.length === 0) delete targetRow.cells;
    }
    const targetReference = (reference: string): string | undefined => {
      const position = parseA1Cell(reference);
      if (
        !position ||
        position.row < dataStart ||
        position.row > selected.endRow ||
        position.col < selected.startColumn ||
        position.col > selected.endColumn
      )
        return undefined;
      const row = targetRows.get(position.row);
      return row === undefined ? undefined : this.#referenceOf(row, position.col);
    };
    sheet.hyperlinks = sheet.hyperlinks?.map((hyperlink) => {
      const cell = targetReference(hyperlink.cell);
      return cell ? { ...hyperlink, cell } : hyperlink;
    });
    sheet.comments = sheet.comments?.map((comment) => {
      const cell = targetReference(comment.cell);
      if (!cell) return comment;
      const position = parseA1Cell(comment.cell)!;
      const targetRow = targetRows.get(position.row)!;
      const rowDelta = targetRow - position.row;
      return {
        ...comment,
        cell,
        ...(comment.anchor
          ? {
              anchor: {
                ...comment.anchor,
                from: { ...comment.anchor.from, row: comment.anchor.from.row + rowDelta },
                to: { ...comment.anchor.to, row: comment.anchor.to.row + rowDelta },
              },
            }
          : {}),
      };
    });
    const drawingRange = { ...selected, startRow: dataStart };
    remapDrawingRows(sheet.images, drawingRange, targetRows);
    remapDrawingRows(sheet.charts, drawingRange, targetRows);
    remapDrawingRows(sheet.chartExs, drawingRange, targetRows);
    remapDrawingRows(sheet.smartArts, drawingRange, targetRows);
    remapDrawingRows(sheet.shapes, drawingRange, targetRows);
    remapDrawingRows(sheet.connectors, drawingRange, targetRows);
    remapDrawingRows(sheet.groups, drawingRange, targetRows);
    remapDrawingRows(sheet.contentParts, drawingRange, targetRows);
    sheet.rows?.sort(
      (left, right) =>
        (left.rowNumber ?? sheet.rows!.indexOf(left) + 1) -
        (right.rowNumber ?? sheet.rows!.indexOf(right) + 1),
    );
    const sortState = {
      ref: reference,
      conditions: [
        {
          ref: `${this.#referenceOf(dataStart, sortColumn)}:${this.#referenceOf(selected.endRow, sortColumn)}`,
          descending: direction === "descending",
        },
      ],
    };
    if (table) table.sortState = sortState;
    else sheet.sortState = sortState;
    const after = structuredClone(sheet);
    if (JSON.stringify(before) === JSON.stringify(after)) return;
    this.#history.push({
      kind: "worksheet",
      sheet,
      before,
      after,
      previousSelected: { ...this.#selected },
      nextSelected: { ...this.#selected },
    });
    this.#redo = [];
    this.#recalculate(true);
    this.#render();
    this.#dispatch("docen:change");
  }

  #removeDuplicates(): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    const selection = this.#selectionRange();
    const selected =
      selection.startRow === selection.endRow && selection.startColumn === selection.endColumn
        ? (this.#usedRangeContaining(sheet, this.#selected) ?? selection)
        : selection;
    if (selected.startRow >= selected.endRow) return;
    const reference = `${this.#referenceOf(selected.startRow, selected.startColumn)}:${this.#referenceOf(selected.endRow, selected.endColumn)}`;
    const table = (sheet.tables ?? []).find((item) => item.ref === reference);
    const hasHeader = table ? table.headerRowCount !== 0 : selected.startRow === 1;
    const dataStart = hasHeader ? selected.startRow + 1 : selected.startRow;
    if (dataStart > selected.endRow) return;

    const sourceRows = Array.from({ length: selected.endRow - dataStart + 1 }, (_, index) => {
      const rowNumber = dataStart + index;
      return {
        rowNumber,
        cells: Array.from(
          { length: selected.endColumn - selected.startColumn + 1 },
          (_, columnIndex) => {
            const column = selected.startColumn + columnIndex;
            const cell = this.#findCell(sheet, rowNumber, column);
            return cell
              ? structuredClone(cell)
              : { reference: this.#referenceOf(rowNumber, column) };
          },
        ),
      };
    });
    const seen = new Set<string>();
    const uniqueRows = sourceRows.filter((row) => {
      const key = JSON.stringify(
        row.cells.map((cell) => this.#displayOf(cell).trim().toLocaleLowerCase()),
      );
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
    if (uniqueRows.length === sourceRows.length) return;

    const before = structuredClone(sheet);
    for (let index = 0; index < sourceRows.length; index += 1) {
      const targetRow = dataStart + index;
      const source = uniqueRows[index];
      for (let columnIndex = 0; columnIndex < sourceRows[index]!.cells.length; columnIndex += 1) {
        const column = selected.startColumn + columnIndex;
        const target = this.#findCell(sheet, targetRow, column);
        const cell = source
          ? structuredClone(source.cells[columnIndex]!)
          : { reference: this.#referenceOf(targetRow, column) };
        if (source) {
          cell.reference = this.#referenceOf(targetRow, column);
          if (cell.formula !== undefined)
            cell.formula = shiftFormula(cell.formula, targetRow - source.rowNumber, 0);
        }
        if (target) this.#restoreCell(target, cell);
        else if (source && Object.keys(cell).some((key) => key !== "reference")) {
          const created = this.#cellAt(sheet, targetRow, column);
          this.#restoreCell(created, cell);
        }
      }
    }
    const compactEnd = dataStart + uniqueRows.length - 1;
    const compactReference = `${this.#referenceOf(selected.startRow, selected.startColumn)}:${this.#referenceOf(compactEnd, selected.endColumn)}`;
    if (table) table.ref = compactReference;
    const autoFilter = sheet.autoFilter;
    const autoFilterReference = filterRangeOf(autoFilter);
    if (
      autoFilterReference &&
      autoFilterReference.startRow === selected.startRow &&
      autoFilterReference.endRow === selected.endRow &&
      autoFilterReference.startColumn === selected.startColumn &&
      autoFilterReference.endColumn === selected.endColumn
    ) {
      if (typeof autoFilter === "string") sheet.autoFilter = compactReference;
      else if (autoFilter) sheet.autoFilter = { ...autoFilter, ref: compactReference };
    }
    const after = structuredClone(sheet);
    this.#history.push({
      kind: "worksheet",
      sheet,
      before,
      after,
      previousSelected: { ...this.#selected },
      nextSelected: { ...this.#selected },
    });
    this.#redo = [];
    this.#recalculate(true);
    this.#render();
    this.#dispatch("docen:change");
  }

  #textToColumns(delimiter: TextToColumnsDelimiter): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    const selection = this.#selectionRange();
    const selected =
      selection.startRow === selection.endRow && selection.startColumn === selection.endColumn
        ? (this.#usedRangeContaining(sheet, this.#selected) ?? selection)
        : selection;
    if (this.#hasArrayFormulaFollower(sheet, selected)) {
      this.#rejectArrayFormulaEdit();
      return;
    }
    const sourceColumn = this.#selected.column;
    if (sourceColumn < selected.startColumn || sourceColumn > selected.endColumn) return;
    const rows = Array.from({ length: selected.endRow - selected.startRow + 1 }, (_, index) => {
      const row = selected.startRow + index;
      const value = this.#displayOf(this.#cellOf(sheet, row, sourceColumn));
      return { row, parts: splitTextColumn(value, delimiter) };
    });
    const width = Math.max(...rows.map(({ parts }) => parts.length));
    if (width <= 1) return;
    const before = structuredClone(sheet);
    for (const { row, parts } of rows) {
      for (let offset = 0; offset < width; offset += 1) {
        const column = sourceColumn + offset;
        if (column > MAX_COLUMNS) break;
        const existing = this.#findCell(sheet, row, column);
        const value = parts[offset] ?? "";
        if (value === "" && !existing) continue;
        const cell = existing ?? this.#cellAt(sheet, row, column);
        if (value === "") this.#clearCellValue(cell);
        else this.#applyEntry(cell, value);
      }
    }
    const after = structuredClone(sheet);
    if (JSON.stringify(before) === JSON.stringify(after)) return;
    this.#history.push({
      kind: "worksheet",
      sheet,
      before,
      after,
      previousSelected: { ...this.#selected },
      nextSelected: { ...this.#selected },
    });
    this.#redo = [];
    this.#recalculate(true);
    this.#render();
    this.#dispatch("docen:change");
  }

  #clearSelectedContents(): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    const ranges = [this.#selectionRange(), ...this.#additionalSelections];
    if (this.#rejectLockedEdit(sheet, ranges)) return;
    if (ranges.some((range) => this.#hasArrayFormulaFollower(sheet, range))) {
      this.#rejectArrayFormulaEdit();
      return;
    }
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    const entries: CellChangeEntry[] = [];
    const seen = new Set<string>();
    for (const range of ranges) {
      for (const coordinate of this.#existingCellsInRange(sheet, range)) {
        const key = `${coordinate.row}:${coordinate.column}`;
        if (seen.has(key)) continue;
        seen.add(key);
        const cell = this.#findCell(sheet, coordinate.row, coordinate.column);
        const row = sheet.rows?.find(
          (item, index) => (item.rowNumber ?? index + 1) === coordinate.row,
        );
        if (!cell || !row) continue;
        const before = structuredClone(cell);
        const after = structuredClone(cell);
        this.#clearCellValue(after);
        if (JSON.stringify(before) === JSON.stringify(after)) continue;
        this.#restoreCell(cell, after);
        entries.push({
          sheet,
          row,
          cell,
          before,
          after,
          rowCreated: false,
          cellCreated: false,
          rowsPresent: true,
          cellsPresent: true,
        });
      }
    }
    if (entries.length === 0) return;
    this.#history.push({ kind: "cells", entries });
    this.#redo = [];
    this.#recalculate(true);
    this.#render();
    this.#dispatch("docen:change");
  }

  #clearCellValue(cell: CellOptions): void {
    delete cell.formula;
    delete cell.value;
    delete cell.valueRaw;
    delete cell.inlineValueRaw;
    delete cell.cachedValueTypeRaw;
    delete cell.typeRaw;
    delete cell.error;
    delete cell.inline;
    delete cell.sharedIndex;
  }

  #clipboardTextOf(
    ranges: readonly CellRange[],
    sheet: WorksheetOptions,
    selectedRows?: readonly number[],
    selectedColumns?: readonly number[],
  ): string {
    const range = ranges.reduce((bounds, current) => ({
      startRow: Math.min(bounds.startRow, current.startRow),
      endRow: Math.max(bounds.endRow, current.endRow),
      startColumn: Math.min(bounds.startColumn, current.startColumn),
      endColumn: Math.max(bounds.endColumn, current.endColumn),
    }));
    const area = (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1);
    if (selectedRows !== undefined || selectedColumns !== undefined || area <= 10_000) {
      const rows =
        selectedRows ??
        Array.from(
          { length: range.endRow - range.startRow + 1 },
          (_, index) => range.startRow + index,
        );
      const columns =
        selectedColumns ??
        Array.from(
          { length: range.endColumn - range.startColumn + 1 },
          (_, index) => range.startColumn + index,
        );
      return rows
        .map((row) =>
          columns
            .map((column) => {
              if (!ranges.some((selected) => this.#contains(selected, row, column))) return "";
              const cell = this.#findCell(sheet, row, column);
              return cell ? this.#displayOf(cell, this.#styleOf(cell, sheet, row, column)) : "";
            })
            .join("\t"),
        )
        .join("\n");
    }

    // A complete row, column, or sheet selection can cover millions of cells.
    // Export only populated coordinates so the browser clipboard stays useful
    // without allocating a full worksheet-sized TSV string.
    const occupied = new Map<number, Map<number, string>>();
    for (const [rowIndex, row] of (sheet.rows ?? []).entries()) {
      const rowNumber = row.rowNumber ?? rowIndex + 1;
      if (rowNumber < range.startRow || rowNumber > range.endRow) continue;
      for (const [cellIndex, cell] of (row.cells ?? []).entries()) {
        const reference = cell.reference ?? this.#referenceOf(rowNumber, cellIndex + 1);
        const position = parseA1Cell(reference);
        if (
          !position ||
          !ranges.some((selected) => this.#contains(selected, position.row, position.col))
        )
          continue;
        const value = this.#displayOf(cell, this.#styleOf(cell, sheet, position.row, position.col));
        if (value === "" && cell.formula === undefined && cell.value === undefined) continue;
        const values = occupied.get(position.row) ?? new Map<number, string>();
        values.set(position.col, value);
        occupied.set(position.row, values);
      }
    }
    if (occupied.size === 0) return "";
    const rows = [...occupied.keys()].sort((left, right) => left - right);
    const columns = [
      ...new Set([...occupied.values()].flatMap((values) => [...values.keys()])),
    ].sort((left, right) => left - right);
    const occupiedArea = (rows.at(-1)! - rows[0]! + 1) * (columns.at(-1)! - columns[0]! + 1);
    if (occupiedArea <= 10_000)
      return Array.from({ length: rows.at(-1)! - rows[0]! + 1 }, (_, rowIndex) => {
        const row = rows[0]! + rowIndex;
        return Array.from(
          { length: columns.at(-1)! - columns[0]! + 1 },
          (_, columnIndex) => occupied.get(row)?.get(columns[0]! + columnIndex) ?? "",
        ).join("\t");
      }).join("\n");
    return rows
      .map((row) =>
        [...occupied.get(row)!.entries()]
          .sort(([left], [right]) => left - right)
          .map(([, value]) => value)
          .join("\t"),
      )
      .join("\n");
  }

  #contains(range: CellRange, row: number, column: number): boolean {
    return (
      row >= range.startRow &&
      row <= range.endRow &&
      column >= range.startColumn &&
      column <= range.endColumn
    );
  }

  #writeCell(entry: string): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    if (this.#rejectLockedEdit(sheet, [this.#activeCellRange()])) return;
    const rowsPresent = sheet.rows !== undefined;
    const rowIndex = (sheet.rows ?? []).findIndex(
      (row, index) => (row.rowNumber ?? index + 1) === this.#selected.row,
    );
    const rowCreated = rowIndex < 0;
    const cellsPresent = rowIndex >= 0 && sheet.rows![rowIndex]!.cells !== undefined;
    const existing = this.#findCell(sheet, this.#selected.row, this.#selected.column);
    if (existing && entry === this.#entryOf(existing)) {
      this.#discardCellEdit();
      this.#render();
      return;
    }
    if (!existing && entry.trim() === "") {
      this.#discardCellEdit();
      this.#render();
      return;
    }
    if (this.#isArrayFormulaFollower(sheet, this.#selected.row, this.#selected.column)) {
      this.#discardCellEdit();
      this.#render();
      this.#showError("Cannot change part of an array formula.");
      return;
    }
    const cell = existing ?? this.#cellAt(sheet, this.#selected.row, this.#selected.column);
    const row = sheet.rows!.find(
      (item, index) => (item.rowNumber ?? index + 1) === this.#selected.row,
    )!;
    const sharedFormula =
      existing?.formula &&
      typeof existing.formula === "object" &&
      existing.formula.type === "shared" &&
      existing.formula.sharedIndex !== undefined
        ? existing.formula
        : undefined;
    const sharedFormulaIndex = sharedFormula?.sharedIndex;
    const dissolveSharedFormula = sharedFormulaIndex !== undefined && !entry.trim().startsWith("=");
    const beforeSheet = dissolveSharedFormula ? structuredClone(sheet) : undefined;
    if (dissolveSharedFormula && sharedFormulaIndex !== undefined)
      this.#dissolveSharedFormulaGroup(sheet, sharedFormulaIndex);
    const before = existing ? structuredClone(cell) : null;
    const sharedFormulaMaster =
      existing?.formula &&
      typeof existing.formula === "object" &&
      existing.formula.type === "shared" &&
      existing.formula.formula !== "";
    this.#applyEntry(cell, entry, sharedFormulaMaster === true);
    this.#recalculate(true);
    const after = structuredClone(cell);
    if (beforeSheet) {
      const afterSheet = structuredClone(sheet);
      this.#history.push({
        kind: "worksheet",
        sheet,
        before: beforeSheet,
        after: afterSheet,
        previousSelected: { ...this.#selected },
        nextSelected: { ...this.#selected },
      });
      this.#redo = [];
      this.#discardCellEdit();
      this.#render();
      this.#dispatch("docen:change");
      return;
    }
    if (before && JSON.stringify(before) === JSON.stringify(after)) {
      this.#discardCellEdit();
      this.#render();
      return;
    }
    this.#history.push({
      kind: "cell",
      sheet,
      row,
      cell,
      before,
      after,
      rowCreated,
      cellCreated: existing === undefined,
      rowsPresent,
      cellsPresent,
    });
    this.#redo = [];
    this.#discardCellEdit();
    this.#render();
    this.#dispatch("docen:change");
  }

  #applyPercentStyle(): void {
    this.#updateSelectedStyle((style) => {
      style.numFmt = "0%";
    });
  }

  #writeSelectedCells(entry: string): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    const ranges = [this.#selectionRange(), ...this.#additionalSelections];
    if (this.#rejectLockedEdit(sheet, ranges)) return;
    if (ranges.some((range) => this.#hasArrayFormulaFollower(sheet, range))) {
      this.#rejectArrayFormulaEdit();
      return;
    }
    this.#discardCellEdit();
    this.#editSelectedCells(
      sheet,
      entry.trim() === "",
      (cell, coordinate) => {
        const targetEntry = entry.startsWith("=")
          ? `=${shiftOfficeFormula(entry.slice(1), { rows: coordinate.row - this.#selected.row, columns: coordinate.column - this.#selected.column })}`
          : entry;
        this.#applyEntry(cell, targetEntry);
      },
      true,
    );
  }

  #editSelectedCells(
    sheet: WorksheetOptions,
    existingOnly: boolean,
    edit: (cell: CellOptions, coordinate: { row: number; column: number }, row: RowOptions) => void,
    recalculate: boolean,
    ranges = [this.#selectionRange(), ...this.#additionalSelections],
  ): void {
    const coordinates: { row: number; column: number }[] = [];
    const seen = new Set<string>();
    const rejectFill = (): void => {
      this.#render();
      this.#showError(workbookText("Edit up to 100,000 cells at a time.", this));
    };
    for (const range of ranges) {
      const area = (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1);
      if (!existingOnly && area > MAX_FILL_CELLS) return rejectFill();
      const source = existingOnly
        ? this.#existingCellsInRange(sheet, range)
        : Array.from({ length: area }, (_, index) => ({
            row: range.startRow + Math.floor(index / (range.endColumn - range.startColumn + 1)),
            column: range.startColumn + (index % (range.endColumn - range.startColumn + 1)),
          }));
      for (const coordinate of source) {
        const key = `${coordinate.row}:${coordinate.column}`;
        if (!seen.has(key)) {
          seen.add(key);
          coordinates.push(coordinate);
          if (!existingOnly && coordinates.length > MAX_FILL_CELLS) return rejectFill();
        }
      }
    }
    const entries: CellChangeEntry[] = [];
    const rows = new Map((sheet.rows ?? []).map((row, index) => [row.rowNumber ?? index + 1, row]));
    const cellIndexes = new Map<RowOptions, Map<string, CellOptions>>();
    for (const coordinate of coordinates) {
      const rowsPresent = sheet.rows !== undefined;
      let row = rows.get(coordinate.row);
      const rowCreated = row === undefined;
      if (!row) {
        row = { rowNumber: coordinate.row };
        (sheet.rows ??= []).push(row);
        rows.set(coordinate.row, row);
      }
      const cellsPresent = row.cells !== undefined;
      let cells = cellIndexes.get(row);
      if (!cells) {
        cells = new Map(
          (row.cells ?? []).map((cell, index) => [
            cell.reference ?? this.#referenceOf(coordinate.row, index + 1),
            cell,
          ]),
        );
        cellIndexes.set(row, cells);
      }
      const reference = this.#referenceOf(coordinate.row, coordinate.column);
      const existing = cells.get(reference);
      const cell = existing ?? this.#newCell(sheet, row, coordinate.column, reference);
      if (!existing) (row.cells ??= []).push(cell);
      const before = existing ? structuredClone(cell) : null;
      edit(cell, coordinate, row);
      const after = structuredClone(cell);
      if (before && JSON.stringify(before) === JSON.stringify(after)) continue;
      entries.push({
        sheet,
        row,
        cell,
        before,
        after,
        rowCreated,
        cellCreated: existing === undefined,
        rowsPresent,
        cellsPresent,
      });
    }
    if (entries.length === 0) return;
    this.#history.push({ kind: "cells", entries });
    this.#redo = [];
    if (recalculate) this.#recalculate(true);
    this.#render();
    this.#dispatch("docen:change");
  }

  #autoSum(): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    const { row, column } = this.#selected;
    const hasEntry = (targetRow: number, targetColumn: number): boolean =>
      this.#entryOf(this.#cellOf(sheet, targetRow, targetColumn)).trim() !== "";

    let firstRow = row - 1;
    while (firstRow >= 1 && hasEntry(firstRow, column)) firstRow -= 1;
    if (firstRow < row - 1) {
      this.#writeCell(
        `=SUM(${this.#referenceOf(firstRow + 1, column)}:${this.#referenceOf(row - 1, column)})`,
      );
      return;
    }

    let firstColumn = column - 1;
    while (firstColumn >= 1 && hasEntry(row, firstColumn)) firstColumn -= 1;
    if (firstColumn < column - 1)
      this.#writeCell(
        `=SUM(${this.#referenceOf(row, firstColumn + 1)}:${this.#referenceOf(row, column - 1)})`,
      );
  }

  #formattableSheet(): WorksheetOptions | null {
    const sheet = this.activeSheet;
    if (sheet?.protection?.sheet && sheet.protection.formatCells !== false) {
      this.#showError(
        workbookText("Cell formatting is disabled on this protected worksheet.", this),
      );
      return null;
    }
    return sheet;
  }

  #updateSelectedStyle(mutator: (style: CellStyle) => void, expandMerged = false): void {
    const sheet = this.#formattableSheet();
    if (!sheet) return;
    const ranges = [
      expandMerged ? this.#displayedSelection(sheet) : this.#selectionRange(),
      ...this.#additionalSelections,
    ];
    const columns = ranges.every((range) => range.startRow === 1 && range.endRow === MAX_ROWS);
    const rows = ranges.every(
      (range) => range.startColumn === 1 && range.endColumn === MAX_COLUMNS,
    );
    if (columns !== rows) {
      this.#formatAxis(sheet, ranges, columns ? "column" : "row", mutator);
      return;
    }
    this.#editSelectedCells(
      sheet,
      false,
      (cell, coordinate, row) => {
        const style = structuredClone(
          this.#styleOf(cell, sheet, coordinate.row, coordinate.column, row) ?? {},
        );
        mutator(style);
        cell.style = style;
        delete cell.styleRaw;
      },
      false,
      ranges,
    );
  }

  #applyCellBorder(value?: string): void {
    if (
      value === "all" ||
      value === "none" ||
      value === "outside" ||
      value === "top" ||
      value === "bottom" ||
      value === "left" ||
      value === "right"
    )
      this.#borderPreset = value;
    const preset = this.#borderPreset;
    const line = { style: "thin", color: { auto: true } } as const;
    if (preset === "all" || preset === "none") {
      this.#updateSelectedStyle((style) => {
        const border = style.border ?? {};
        if (preset === "none") {
          style.border = {};
          for (const side of [
            ...BORDER_SIDES,
            "start",
            "end",
            "diagonal",
            "horizontal",
            "vertical",
          ] as const) {
            if (border[side]) style.border[side] = { style: "none" };
          }
        } else {
          for (const side of BORDER_SIDES) border[borderKey(style, side)] = line;
          style.border = border;
        }
      }, true);
      return;
    }
    const sheet = this.#formattableSheet();
    if (!sheet) return;
    const sides = preset === "outside" ? BORDER_SIDES : [preset];
    const edges = [this.#displayedSelection(sheet), ...this.#additionalSelections].flatMap(
      (range) =>
        sides.map((side) => {
          const edge = { ...range };
          if (side === "top") edge.endRow = range.startRow;
          if (side === "bottom") edge.startRow = range.endRow;
          if (side === "left") edge.endColumn = range.startColumn;
          if (side === "right") edge.startColumn = range.endColumn;
          return { side, edge };
        }),
    );
    this.#editSelectedCells(
      sheet,
      false,
      (cell, point, row) => {
        const style = structuredClone(
          this.#styleOf(cell, sheet, point.row, point.column, row) ?? {},
        );
        for (const { side, edge } of edges) {
          if (this.#contains(edge, point.row, point.column))
            (style.border ??= {})[borderKey(style, side)] = line;
        }
        cell.style = style;
        delete cell.styleRaw;
      },
      false,
      edges.map((item) => item.edge),
    );
  }

  #formatAxis(
    sheet: WorksheetOptions,
    ranges: CellRange[],
    axis: WorksheetAxis,
    mutator: (style: CellStyle) => void,
  ): void {
    const workbook = this.#workbook!;
    const spans = this.#axisSpans(ranges, axis);
    if (
      axis === "row" &&
      spans.reduce((total, span) => total + span.end - span.start + 1, 0) > MAX_FILL_CELLS
    ) {
      this.#showError(workbookText("Edit up to 100,000 cells at a time.", this));
      return;
    }
    const before = this.#captureStructureSnapshot(workbook);
    const styles = new Styles();
    styles.adopt({ ...workbook, cellXfs: workbook.cellXfs?.length ? workbook.cellXfs : undefined });
    const register = (base?: CellStyle): number => {
      const style = structuredClone(base ?? this.#styleFromIndex(0) ?? {});
      mutator(style);
      return styles.register(style);
    };
    for (const [position, row] of (sheet.rows ?? []).entries()) {
      const number = row.rowNumber ?? position + 1;
      if (axis === "row" && !spans.some((span) => span.start <= number && number <= span.end))
        continue;
      for (const [index, cell] of (row.cells ?? []).entries()) {
        const column = cell.reference ? parseA1Cell(cell.reference)?.col : index + 1;
        if (
          column === undefined ||
          (axis === "column" && !spans.some((span) => span.start <= column && column <= span.end))
        )
          continue;
        cell.style = register(this.#styleOf(cell, sheet, number, column, row));
        delete cell.styleRaw;
      }
    }
    for (const { start, end } of spans) {
      if (axis === "column")
        sheet.columns = styledColumns(sheet.columns ?? [], start, end, (index) =>
          register(this.#styleValue(index)),
        );
      else
        sheet.rows = styledRows(sheet.rows ?? [], start, end, (style) =>
          register(this.#styleValue(style)),
        );
    }
    storeAxisStyles(workbook, styles);
    this.#history.push({
      kind: "structure",
      before,
      after: this.#captureStructureSnapshot(workbook),
      previousSelected: { ...this.#selected },
      nextSelected: { ...this.#selected },
    });
    this.#redo = [];
    this.#render();
    this.#dispatch("docen:change");
  }

  #existingCellsInRange(
    sheet: WorksheetOptions,
    range: CellRange,
  ): { row: number; column: number }[] {
    const coordinates: { row: number; column: number }[] = [];
    for (const [index, row] of (sheet.rows ?? []).entries()) {
      const rowNumber = row.rowNumber ?? index + 1;
      if (rowNumber < range.startRow || rowNumber > range.endRow) continue;
      for (const [cellIndex, cell] of (row.cells ?? []).entries()) {
        const reference = cell.reference ?? this.#referenceOf(rowNumber, cellIndex + 1);
        const parsed = parseA1Cell(reference);
        if (
          parsed &&
          parsed.row >= range.startRow &&
          parsed.row <= range.endRow &&
          parsed.col >= range.startColumn &&
          parsed.col <= range.endColumn
        )
          coordinates.push({ row: parsed.row, column: parsed.col });
      }
    }
    return coordinates;
  }

  #undo(): void {
    const edit = this.#history.pop();
    if (!edit) return;
    if (edit.kind === "structure") {
      if (!this.#workbook) return;
      this.#restoreWorkbook(edit.before);
      this.#selected = { ...edit.previousSelected };
      this.#redo.push(edit);
      this.#recalculate(true);
      this.#render();
      this.#dispatch("docen:change");
      return;
    }
    if (edit.kind === "worksheet") {
      this.#restoreWorksheet(edit.sheet, edit.before, edit.restoreScroll);
      this.#selected = { ...edit.previousSelected };
      this.#redo.push(edit);
      this.#render();
      this.#dispatch("docen:change");
      return;
    }
    if (edit.kind === "sheet") {
      this.#saveSheetScroll();
      this.#rememberSheetSelection();
      const worksheets = this.#workbook?.worksheets;
      if (worksheets) {
        worksheets.splice(edit.index, 1);
        updateSheetIndices(edit.workbook, edit.sheet, edit.tab, false);
      }
      this.#workbook = edit.previousWorkbook;
      if (this.#workbook && !edit.worksheetsPresent) delete this.#workbook.worksheets;
      this.#sheetIndex = Math.min(
        edit.previousSheetIndex,
        Math.max(0, (this.#workbook?.worksheets?.length ?? 1) - 1),
      );
      this.#restoreSheetSelection();
      this.#syncViewFromSheet();
      this.#redo.push(edit);
      this.#render();
      this.#dispatch("docen:change");
      return;
    }
    if (edit.kind === "cells") {
      for (const entry of [...edit.entries].reverse()) this.#undoCellChangeEntry(entry);
      for (const change of edit.names ?? [])
        this.#workbook!.definedNames![change.index]!.value = change.before;
      if (edit.selection?.sheet === this.activeSheet) this.#applySelection(edit.selection.before);
      this.#recalculate(true);
      this.#redo.push(edit);
      this.#render();
      this.#dispatch("docen:change");
      return;
    }
    if (edit.cellCreated) {
      edit.row.cells = edit.row.cells?.filter((cell) => cell !== edit.cell);
      if (edit.rowCreated) {
        edit.sheet.rows = edit.sheet.rows?.filter((row) => row !== edit.row);
        if (!edit.rowsPresent) delete edit.sheet.rows;
      } else if (!edit.cellsPresent) {
        delete edit.row.cells;
      }
    } else if (edit.before) {
      this.#restoreCell(edit.cell, edit.before);
    }
    this.#recalculate(true);
    this.#redo.push(edit);
    this.#render();
    this.#dispatch("docen:change");
  }

  #redoEdit(): void {
    const edit = this.#redo.pop();
    if (!edit) return;
    if (edit.kind === "structure") {
      if (!this.#workbook) return;
      this.#restoreWorkbook(edit.after);
      this.#selected = { ...edit.nextSelected };
      this.#history.push(edit);
      this.#recalculate(true);
      this.#render();
      this.#dispatch("docen:change");
      return;
    }
    if (edit.kind === "worksheet") {
      this.#restoreWorksheet(edit.sheet, edit.after, edit.restoreScroll);
      this.#selected = { ...edit.nextSelected };
      this.#history.push(edit);
      this.#render();
      this.#dispatch("docen:change");
      return;
    }
    if (edit.kind === "sheet") {
      this.#saveSheetScroll();
      this.#rememberSheetSelection();
      this.#workbook = edit.workbook;
      const worksheets = (this.#workbook.worksheets ??= []);
      worksheets.splice(edit.index, 0, edit.sheet);
      updateSheetIndices(edit.workbook, edit.sheet, edit.tab, true);
      this.#sheetIndex = edit.index;
      this.#restoreSheetSelection();
      this.#syncViewFromSheet();
      this.#history.push(edit);
      this.#render();
      this.#dispatch("docen:change");
      return;
    }
    if (edit.kind === "cells") {
      for (const entry of edit.entries) this.#redoCellChangeEntry(entry);
      for (const change of edit.names ?? [])
        this.#workbook!.definedNames![change.index]!.value = change.after;
      if (edit.selection?.sheet === this.activeSheet) this.#applySelection(edit.selection.after);
      this.#recalculate(true);
      this.#history.push(edit);
      this.#render();
      this.#dispatch("docen:change");
      return;
    }
    if (edit.rowCreated && !edit.sheet.rows?.includes(edit.row)) {
      (edit.sheet.rows ??= []).push(edit.row);
    }
    if (edit.cellCreated && !edit.row.cells?.includes(edit.cell)) {
      (edit.row.cells ??= []).push(edit.cell);
    }
    this.#restoreCell(edit.cell, edit.after);
    this.#recalculate(true);
    this.#history.push(edit);
    this.#render();
    this.#dispatch("docen:change");
  }

  #restoreCell(cell: CellOptions, snapshot: CellOptions): void {
    for (const key of Object.keys(cell) as (keyof CellOptions)[]) delete cell[key];
    Object.assign(cell, structuredClone(snapshot));
  }

  #restoreWorksheet(
    sheet: WorksheetOptions,
    snapshot: WorksheetOptions,
    restoreScroll = false,
  ): void {
    if (!restoreScroll && sheet === this.activeSheet) this.#saveSheetScroll();
    const paneOrigin = sheet.freezePanes?.topLeftCell;
    const sheetOrigin = sheet.sheetView?.topLeftCell;
    for (const key of Object.keys(sheet) as (keyof WorksheetOptions)[]) delete sheet[key];
    Object.assign(sheet, structuredClone(snapshot));
    if (restoreScroll) {
      if (sheet === this.activeSheet) this.#restoreSheetScroll = true;
      return;
    }
    if (sheet.freezePanes && paneOrigin !== undefined) sheet.freezePanes.topLeftCell = paneOrigin;
    if (sheetOrigin !== undefined)
      sheet.sheetView = { ...sheet.sheetView, topLeftCell: sheetOrigin };
  }

  #restoreWorkbook(snapshot: StructureSnapshot): void {
    const workbook = this.#workbook;
    if (!workbook) return;
    for (const key of Object.keys(workbook) as (keyof WorkbookOptions)[]) delete workbook[key];
    Object.assign(workbook, structuredClone(snapshot.value));
    if (!snapshot.worksheetsPresent) return;
    workbook.worksheets = snapshot.worksheets.map((sheetSnapshot) => {
      const sheet = sheetSnapshot.target;
      for (const key of Object.keys(sheet) as (keyof WorksheetOptions)[]) delete sheet[key];
      Object.assign(sheet, structuredClone(sheetSnapshot.value));
      if (!sheetSnapshot.rowsPresent) return sheet;
      sheet.rows = sheetSnapshot.rows.map((rowSnapshot) => {
        const row = rowSnapshot.target;
        for (const key of Object.keys(row) as (keyof RowOptions)[]) delete row[key];
        Object.assign(row, structuredClone(rowSnapshot.value));
        if (!rowSnapshot.cellsPresent) return row;
        row.cells = rowSnapshot.cells.map((cellSnapshot) => {
          this.#restoreCell(cellSnapshot.target, cellSnapshot.value);
          return cellSnapshot.target;
        });
        return row;
      });
      return sheet;
    });
  }

  #captureStructureSnapshot(workbook: WorkbookOptions): StructureSnapshot {
    return {
      value: structuredClone(
        Object.fromEntries(
          Object.entries(workbook).filter(([key]) => key !== "worksheets"),
        ) as Omit<WorkbookOptions, "worksheets">,
      ),
      worksheetsPresent: workbook.worksheets !== undefined,
      worksheets: (workbook.worksheets ?? []).map((sheet) => ({
        target: sheet,
        value: structuredClone(
          Object.fromEntries(Object.entries(sheet).filter(([key]) => key !== "rows")) as Omit<
            WorksheetOptions,
            "rows"
          >,
        ),
        rowsPresent: sheet.rows !== undefined,
        rows: (sheet.rows ?? []).map((row) => ({
          target: row,
          value: structuredClone(
            Object.fromEntries(Object.entries(row).filter(([key]) => key !== "cells")) as Omit<
              RowOptions,
              "cells"
            >,
          ),
          cellsPresent: row.cells !== undefined,
          cells: (row.cells ?? []).map((cell) => ({ target: cell, value: structuredClone(cell) })),
        })),
      })),
    };
  }

  #recordWorksheetChange(sheet: WorksheetOptions, before: WorksheetOptions): void {
    const after = structuredClone(sheet);
    if (JSON.stringify(before) === JSON.stringify(after)) return;
    this.#history.push({
      kind: "worksheet",
      sheet,
      before,
      after,
      previousSelected: { ...this.#selected },
      nextSelected: { ...this.#selected },
    });
    this.#redo = [];
    this.#render();
    this.#dispatch("docen:change");
  }

  #undoCellChangeEntry(entry: CellChangeEntry): void {
    if (entry.cellCreated) {
      entry.row.cells = entry.row.cells?.filter((cell) => cell !== entry.cell);
      if (entry.rowCreated) {
        entry.sheet.rows = entry.sheet.rows?.filter((row) => row !== entry.row);
        if (!entry.rowsPresent) delete entry.sheet.rows;
      } else if (!entry.cellsPresent) {
        delete entry.row.cells;
      }
    } else if (entry.before) {
      this.#restoreCell(entry.cell, entry.before);
    }
  }

  #redoCellChangeEntry(entry: CellChangeEntry): void {
    if (entry.rowCreated && !entry.sheet.rows?.includes(entry.row))
      (entry.sheet.rows ??= []).push(entry.row);
    if (entry.cellCreated && !entry.row.cells?.includes(entry.cell))
      (entry.row.cells ??= []).push(entry.cell);
    this.#restoreCell(entry.cell, entry.after);
  }

  #clearHistory(): void {
    this.#history = [];
    this.#redo = [];
  }

  #adjacentCell(
    cell: { row: number; column: number },
    rowDelta: number,
    columnDelta: number,
  ): { row: number; column: number } {
    const sheet = this.activeSheet;
    const range = sheet ? this.#mergeContaining(sheet, cell.row, cell.column) : undefined;
    const bounds = sheet ? SHEET_BOUNDS : { rows: 1, columns: 1 };
    const metrics = sheet ? this.#metricsOf(sheet) : null;
    const nextVisible = (
      current: number,
      delta: number,
      max: number,
      size: (index: number) => number,
      start: number,
    ): number => {
      if (delta === 0) return current;
      let next = start + Math.sign(delta);
      while (next >= 1 && next <= max && size(next) === 0) next += Math.sign(delta);
      return next >= 1 && next <= max ? next : current;
    };
    const row =
      rowDelta === 0
        ? cell.row
        : nextVisible(
            cell.row,
            rowDelta,
            bounds.rows,
            metrics?.rowHeight ?? (() => ROW_HEIGHT),
            rowDelta > 0 ? (range?.endRow ?? cell.row) : (range?.startRow ?? cell.row),
          );
    const column =
      columnDelta === 0
        ? cell.column
        : nextVisible(
            cell.column,
            columnDelta,
            bounds.columns,
            metrics?.columnWidth ?? (() => COLUMN_WIDTH),
            columnDelta > 0
              ? (range?.endColumn ?? cell.column)
              : (range?.startColumn ?? cell.column),
          );
    return this.#selectionOf({ row, column });
  }

  #navigateTo(destination: { row: number; column: number }, extend: boolean): void {
    if (!extend) {
      this.#selected = destination;
      this.#additionalSelections = [];
    }
    this.#selectionEnd = destination;
    this.#scrollCellIntoView(destination);
    this.#updateSelection(false);
  }

  #moveSelection(rowDelta: number, columnDelta: number, extend = false): void {
    const origin = extend ? this.#selectionEnd : this.#selected;
    this.#navigateTo(this.#adjacentCell(origin, rowDelta, columnDelta), extend);
  }

  #advanceCell(key: "Enter" | "Tab", reverse: boolean): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    const range = this.#selectionRange();
    const vertical = key === "Enter";
    const step = reverse ? -1 : 1;
    if (
      !this.#additionalSelections.length &&
      range.startRow === range.endRow &&
      range.startColumn === range.endColumn
    ) {
      this.#moveSelection(vertical ? step : 0, vertical ? 0 : step);
      return;
    }
    const areas = [range, ...this.#additionalSelections];
    const metrics = this.#metricsOf(sheet);
    const visible = (
      index: number,
      low: number,
      high: number,
      row: boolean,
    ): number | undefined => {
      if (index < low || index > high) return undefined;
      const size = row ? metrics.rowHeight : metrics.columnWidth;
      if (size(index) > 0) return index;
      const offset = row ? metrics.rowY : metrics.columnX;
      const found = indexAtOffset(offset(index) - (reverse ? 1 : 0), offset, size, high);
      return found !== undefined && found >= low ? found : undefined;
    };
    for (let pass = 0; pass <= areas.length; pass++) {
      const areaIndex = (areas.length + pass * step) % areas.length;
      const area = areas[areaIndex]!;
      const first = vertical ? area.startRow : area.startColumn;
      const last = vertical ? area.endRow : area.endColumn;
      const outerFirst = vertical ? area.startColumn : area.startRow;
      const outerLast = vertical ? area.endColumn : area.endRow;
      const start = reverse ? last : first;
      const firstVisible = visible(start, first, last, vertical);
      if (firstVisible === undefined) continue;
      let inner =
        pass === 0 ? (vertical ? this.#selected.row : this.#selected.column) + step : firstVisible;
      let outer = reverse ? outerLast : outerFirst;
      if (pass === 0) outer = vertical ? this.#selected.column : this.#selected.row;
      for (
        let cross = visible(outer, outerFirst, outerLast, !vertical);
        cross !== undefined;
        cross = visible(cross + step, outerFirst, outerLast, !vertical)
      ) {
        for (
          let along = visible(inner, first, last, vertical);
          along !== undefined;
          along = visible(along + step, first, last, vertical)
        ) {
          const row: number = vertical ? along : cross;
          const column: number = vertical ? cross : along;
          const merged = this.#mergeContaining(sheet, row, column);
          if (!merged || (row === merged.startRow && column === merged.startColumn)) {
            this.#selected = { row, column };
            this.#selectionEnd = { ...this.#selected };
            this.#selectionOverride = area;
            this.#additionalSelections = areas
              .slice(areaIndex + 1)
              .concat(areas.slice(0, areaIndex));
            this.#updateSelection(true, true);
            return;
          }
          if (!reverse) along = vertical ? merged.endRow : merged.endColumn;
          else if (vertical && cross === merged.startColumn) along = merged.startRow + 1;
          else if (!vertical && cross === merged.startRow) along = merged.startColumn + 1;
          else along = vertical ? merged.startRow : merged.startColumn;
        }
        inner = firstVisible;
      }
    }
  }

  #jumpSelection(rowDelta: number, columnDelta: number, extend = false): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    const bounds = SHEET_BOUNDS;
    const vertical = rowDelta !== 0;
    const origin = extend ? this.#selectionEnd : this.#selected;
    const position = vertical ? origin.row : origin.column;
    const fixed = vertical ? origin.column : origin.row;
    const limit = vertical ? bounds.rows : bounds.columns;
    const occupied = (sheet.rows ?? []).flatMap((row, rowIndex) => {
      const rowNumber = row.rowNumber ?? rowIndex + 1;
      if (vertical ? rowNumber < 1 || rowNumber > bounds.rows : rowNumber !== fixed) return [];
      return (row.cells ?? []).flatMap((cell, cellIndex) => {
        const reference = cell.reference ?? this.#referenceOf(rowNumber, cellIndex + 1);
        const parsed = parseA1Cell(reference);
        if (!parsed || this.#entryOf(cell).trim() === "") return [];
        if (vertical ? parsed.col !== fixed : parsed.row !== fixed) return [];
        return [vertical ? parsed.row : parsed.col];
      });
    });
    const positions = [...new Set(occupied)].sort((left, right) => left - right);
    const direction = Math.sign(vertical ? rowDelta : columnDelta);
    const currentOccupied = positions.includes(position);
    let nextPosition = direction > 0 ? limit : 1;
    if (currentOccupied) {
      let index = positions.indexOf(position);
      const contiguous = positions[index + direction] === positions[index]! + direction;
      if (contiguous) {
        while (positions[index + direction] === positions[index]! + direction) index += direction;
        nextPosition = positions[index]!;
      } else {
        const next =
          direction > 0
            ? positions.find((value) => value > position)
            : positions.findLast((value) => value < position);
        if (next !== undefined) nextPosition = next;
      }
    } else {
      const next =
        direction > 0
          ? positions.find((value) => value > position)
          : positions.findLast((value) => value < position);
      if (next !== undefined) nextPosition = next;
    }
    const row = vertical ? nextPosition : fixed;
    const column = vertical ? fixed : nextPosition;
    this.#navigateTo(this.#selectionOf({ row, column }), extend);
  }

  #selectionRange(): CellRange {
    if (this.#selectionOverride) return this.#selectionOverride;
    return {
      startRow: Math.min(this.#selectionEnd.row, this.#selected.row),
      endRow: Math.max(this.#selectionEnd.row, this.#selected.row),
      startColumn: Math.min(this.#selectionEnd.column, this.#selected.column),
      endColumn: Math.max(this.#selectionEnd.column, this.#selected.column),
    };
  }

  #displayedSelection(sheet: WorksheetOptions): CellRange {
    const range = this.#selectionRange();
    if (range.startRow !== range.endRow || range.startColumn !== range.endColumn) return range;
    return this.#mergeContaining(sheet, range.startRow, range.startColumn) ?? range;
  }

  #usedRangeContaining(
    sheet: WorksheetOptions,
    cell: { row: number; column: number },
  ): CellRange | undefined {
    const occupied = new Set(
      (sheet.rows ?? []).flatMap((row, rowIndex) => {
        const rowNumber = row.rowNumber ?? rowIndex + 1;
        return (row.cells ?? []).flatMap((item, cellIndex) => {
          if (this.#entryOf(item).trim() === "") return [];
          const reference = item.reference ?? this.#referenceOf(rowNumber, cellIndex + 1);
          const parsed = parseA1Cell(reference);
          return parsed ? [`${parsed.row}:${parsed.col}`] : [];
        });
      }),
    );
    const keyOf = (row: number, column: number): string => `${row}:${column}`;
    const start = keyOf(cell.row, cell.column);
    if (!occupied.has(start)) return undefined;
    let range: CellRange = {
      startRow: cell.row,
      endRow: cell.row,
      startColumn: cell.column,
      endColumn: cell.column,
    };
    const pending = [cell];
    occupied.delete(start);
    while (pending.length > 0) {
      const current = pending.pop()!;
      range.startRow = Math.min(range.startRow, current.row);
      range.endRow = Math.max(range.endRow, current.row);
      range.startColumn = Math.min(range.startColumn, current.column);
      range.endColumn = Math.max(range.endColumn, current.column);
      for (const neighbor of [
        { row: current.row - 1, column: current.column },
        { row: current.row + 1, column: current.column },
        { row: current.row, column: current.column - 1 },
        { row: current.row, column: current.column + 1 },
      ]) {
        const key = keyOf(neighbor.row, neighbor.column);
        if (!occupied.delete(key)) continue;
        pending.push(neighbor);
      }
    }
    return range;
  }

  #usedRangeOf(sheet: WorksheetOptions): CellRange | undefined {
    let endRow = 0;
    let endColumn = 0;
    for (const [rowIndex, row] of (sheet.rows ?? []).entries()) {
      const rowNumber = row.rowNumber ?? rowIndex + 1;
      for (const [cellIndex, cell] of (row.cells ?? []).entries()) {
        if (this.#entryOf(cell).trim() === "") continue;
        const reference = cell.reference ?? this.#referenceOf(rowNumber, cellIndex + 1);
        const parsed = parseA1Cell(reference);
        if (!parsed) continue;
        endRow = Math.max(endRow, parsed.row);
        endColumn = Math.max(endColumn, parsed.col);
      }
    }
    if (endRow === 0 || endColumn === 0) return undefined;
    return { startRow: 1, endRow, startColumn: 1, endColumn };
  }

  #selectionOf(cell: { row: number; column: number }): { row: number; column: number } {
    const range = this.activeSheet
      ? this.#mergeContaining(this.activeSheet, cell.row, cell.column)
      : undefined;
    return range
      ? { row: range.startRow, column: range.startColumn }
      : { row: cell.row, column: cell.column };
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
      if (item.state !== undefined && item.state !== "visible") continue;
      const tab = document.createElement("button");
      tab.type = "button";
      tab.className = "sheet-tab";
      tab.dataset.sheet = String(index);
      tab.dataset.active = String(index === this.#sheetIndex);
      tab.textContent = item.name ?? `Sheet${index + 1}`;
      const addSheet = tabs.querySelector('[data-action="add-sheet"]');
      tabs.insertBefore(tab, addSheet);
    }
    const status = root.querySelector<HTMLElement>("docen-status-bar");
    this.#updateSelectionStatus();
    status?.setAttribute("zoom", String(this.#zoom));
    this.#updateHistoryButtons();
    this.#updateFormulaBar();
    this.#syncRibbonState();
    this.#syncCommentsPane();
  }

  #showCommentsPane(compose: boolean): void {
    const pane = this.shadowRoot?.querySelector<HTMLElement & { show?: () => void }>(
      '[data-role="comments-pane"]',
    );
    pane?.show?.();
    if (compose) {
      const comments = this.shadowRoot?.querySelector<HTMLElement & { showComposer?: () => void }>(
        '[data-role="comments-pane"] docen-comments-pane',
      );
      comments?.showComposer?.();
    }
  }

  #syncCommentsPane(): void {
    const sheet = this.activeSheet;
    const pane = this.shadowRoot?.querySelector<
      HTMLElement & { comments?: string; activeId?: string }
    >('[data-role="comments-pane"] docen-comments-pane');
    if (!pane) return;
    const comments = sheet?.comments ?? [];
    const cards: CommentCard[] = comments.map((comment, id) => ({
      id,
      author: comment.author,
      initials: comment.author.slice(0, 2).toUpperCase(),
      date: "",
      text: this.#commentTextOf(comment),
    }));
    const selectedReference = this.#selectedReference();
    const activeId = comments.findIndex((comment) => comment.cell === selectedReference);
    pane.comments = JSON.stringify(cards);
    pane.activeId = activeId >= 0 ? String(activeId) : "";
  }

  #commentTextOf(comment: CommentOptions): string {
    return typeof comment.text === "string"
      ? comment.text
      : (comment.text.text ?? comment.text.runs?.map((run) => run.text).join("") ?? "");
  }

  #syncRibbonState(): void {
    const root = this.shadowRoot;
    if (!root) return;
    const style = this.activeSheet
      ? this.#styleOf(
          this.#cellOf(this.activeSheet, this.#selected.row, this.#selected.column),
          this.activeSheet,
          this.#selected.row,
          this.#selected.column,
        )
      : undefined;
    const setPressed = (event: string, pressed: boolean): void => {
      for (const control of root.querySelectorAll<HTMLElement>(
        `docen-ribbon-toggle-button[event="${event}"]`,
      ))
        control.toggleAttribute("pressed", pressed);
    };
    setPressed("bold", style?.font?.bold === true);
    setPressed("italic", style?.font?.italic === true);
    setPressed("underline", Boolean(style?.font?.underline));
    setPressed("wrap-text", style?.alignment?.wrapText === true);
    for (const [event, selected] of [
      ["horizontal-align", style?.alignment?.horizontal],
      ["vertical-align", style?.alignment?.vertical ?? "bottom"],
    ] as const) {
      for (const button of root.querySelectorAll(`docen-ribbon-toggle-button[event="${event}"]`)) {
        button.toggleAttribute("pressed", button.getAttribute("value") === selected);
      }
    }
    const filterMenu = root.querySelector<HTMLElement>('docen-ribbon-menu[event="filter"]');
    if (filterMenu) filterMenu.setAttribute("items", JSON.stringify(this.#filterMenuItems()));
    const setValue = (event: string, value: string): void => {
      root
        .querySelectorAll<HTMLElement>(`docen-ribbon-combobox[event="${event}"]`)
        .forEach((control) => control.setAttribute("value", value));
    };
    setValue("font-name", style?.font?.font ?? "Calibri");
    setValue("font-size", String(style?.font?.size ?? this.#workbook?.fonts?.[0]?.size ?? 11));
    setValue("number-format", style?.numFmt ?? "General");
    const fontColor = root.querySelector<HTMLElement>('docen-color-picker[event="font-color"]');
    fontColor?.setAttribute("default-color", this.#textColorOf(style));
    const highlightColor = root.querySelector<HTMLElement>('docen-color-picker[event="cell-fill"]');
    highlightColor?.setAttribute(
      "default-color",
      fillColorOf(style, (color, fallback) => this.#colorOf(color, fallback)),
    );
    for (const control of root.querySelectorAll<HTMLElement>(
      'docen-ribbon-checkbox[event="gridlines"]',
    ))
      control.toggleAttribute("checked", this.#gridlines);
    for (const control of root.querySelectorAll<HTMLElement>(
      'docen-ribbon-checkbox[event="headings"]',
    ))
      control.toggleAttribute("checked", this.#headings);
    syncCommandSearchAvailability(root);
  }

  #renderGrid(sheet: WorksheetOptions | null): void {
    const surface = this.#surface;
    if (!surface) return;
    if (!sheet) {
      surface.clear();
      return;
    }
    const metrics = this.#metricsOf(sheet);
    const frozen = frozenPaneOf(sheet, SHEET_BOUNDS);
    const reference =
      (frozen.rows || frozen.columns ? sheet.freezePanes?.topLeftCell : undefined) ??
      sheet.sheetView?.topLeftCell;
    const position = this.#restoreSheetScroll && reference ? parseA1Cell(reference) : undefined;
    const origin = this.#restoreSheetScroll
      ? {
          row: Math.min(MAX_ROWS, position?.row ?? 1),
          column: Math.min(MAX_COLUMNS, position?.col ?? 1),
        }
      : undefined;
    const viewport = surface.layout(metrics, frozen, this.#zoom / 100, origin);
    this.#restoreSheetScroll = false;
    const scene = surface.scene();
    if (scene)
      paintWorksheetGrid(scene, metrics, viewport, {
        sheet,
        theme: this.#workbook?.theme,
        selectedRange: this.#displayedSelection(sheet),
        additionalSelections: this.#additionalSelections,
        activeCell: this.#selected,
        formulaRange:
          this.#formulaReference?.sheetIndex === this.#sheetIndex
            ? this.#formulaReference.range
            : undefined,
        gridlines: this.#gridlines,
        headings: this.#headings,
        date1904: this.#workbook?.properties?.date1904 === true,
        cellAt: (row, column) => this.#cellOf(sheet, row, column),
        styleOf: (cell, row, column, layer) => {
          const base = this.#styleOf(cell, sheet, row, column);
          return layer === "effective"
            ? this.#conditionalStyleOf(sheet, row, column, cell, base)
            : base;
        },
        colorOf: (color, fallback) => this.#colorOf(color, fallback),
      });
    if (this.#activeEditor) this.#positionCellEditor(this.#activeEditor);
  }

  #firstVisibleSheetIndex(workbook: WorkbookOptions): number | undefined {
    const index = workbook.worksheets?.findIndex(
      (sheet) => sheet.state === undefined || sheet.state === "visible",
    );
    return index === undefined || index < 0 ? undefined : index;
  }

  #metricsOf(sheet: WorksheetOptions | null): WorksheetMetrics {
    const bounds = SHEET_BOUNDS;
    const rowHeaderWidth = this.#headings
      ? Math.max(ROW_HEADER_WIDTH, String(bounds.rows).length * 7 + 10)
      : 0;
    const sheetFormat = sheet?.sheetFormat === false ? undefined : sheet?.sheetFormat;
    const defaultColumnWidth =
      sheetFormat?.defaultColWidth ??
      (sheetFormat?.baseColWidth === undefined ? undefined : sheetFormat.baseColWidth + 0.7109375);
    const defaultColumnSize =
      defaultColumnWidth === undefined ? COLUMN_WIDTH : this.#columnSizeOf(defaultColumnWidth);
    const columnOverrides: AxisOverride[] = [];
    for (const definition of sheet?.columns ?? []) {
      const start = Math.max(1, definition.min);
      const end = Math.min(bounds.columns, definition.max);
      const width = definition.hidden
        ? 0
        : definition.width === undefined
          ? defaultColumnSize
          : Math.max(24, Math.floor(((256 * definition.width + Math.floor(128 / 7)) / 256) * 7));
      if (start <= end) columnOverrides.push({ start, end, size: width });
    }
    const rowOverrides: AxisOverride[] = sheet ? this.#filteredRowRanges(sheet, bounds.rows) : [];
    const seenRows = new Set<number>();
    for (const [index, row] of (sheet?.rows ?? []).entries()) {
      const rowNumber = row.rowNumber ?? index + 1;
      if (rowNumber < 1 || rowNumber > bounds.rows || seenRows.has(rowNumber)) continue;
      seenRows.add(rowNumber);
      let height =
        sheetFormat?.defaultRowHeight === undefined
          ? ROW_HEIGHT
          : Math.max(12, Math.round((sheetFormat.defaultRowHeight * 96) / 72));
      if (row.hidden ?? sheetFormat?.zeroHeight) height = 0;
      else if (row.height !== undefined) {
        if (typeof row.height === "number")
          height = Math.max(12, Math.round((row.height * 96) / 72));
        else {
          const match = /^([0-9.]+)(pt|px)?$/.exec(row.height);
          if (match)
            height = Math.max(12, Math.round(Number(match[1]) * (match[2] === "pt" ? 96 / 72 : 1)));
        }
      }
      rowOverrides.push({ start: rowNumber, end: rowNumber, size: height });
    }
    const columns = createAxisMetrics(bounds.columns, defaultColumnSize, columnOverrides);
    const defaultRowHeight =
      sheetFormat?.defaultRowHeight === undefined
        ? ROW_HEIGHT
        : Math.max(12, Math.round((sheetFormat.defaultRowHeight * 96) / 72));
    const rows = createAxisMetrics(bounds.rows, defaultRowHeight, rowOverrides);
    const headerHeight = this.#headings ? ROW_HEIGHT : 0;
    const columnX = (column: number): number => rowHeaderWidth + columns.offsetAt(column);
    const rowY = (row: number): number => headerHeight + rows.offsetAt(row);
    const rangeWidth = (startColumn: number, endColumn: number): number =>
      columns.offsetAt(endColumn + 1) - columns.offsetAt(startColumn);
    const rangeHeight = (startRow: number, endRow: number): number =>
      rows.offsetAt(endRow + 1) - rows.offsetAt(startRow);
    return {
      rowHeaderWidth,
      headerHeight,
      width: rowHeaderWidth + columns.total,
      height: headerHeight + rows.total,
      columnX,
      columnWidth: (column) => (column === 0 ? rowHeaderWidth : columns.sizeAt(column)),
      rowY,
      rowHeight: (row) => (row === 0 ? headerHeight : rows.sizeAt(row)),
      rangeWidth,
      rangeHeight,
    };
  }

  #mergeContaining(sheet: WorksheetOptions, row: number, column: number): CellRange | undefined {
    for (const merge of sheet.mergeCells ?? []) {
      const range = parseCellRange(merge.ref);
      if (containsCell(range, row, column)) return range;
    }
    return undefined;
  }

  #rangesOverlap(left: CellRange | undefined, right: CellRange): boolean {
    if (!left) return false;
    return (
      left.startRow <= right.endRow &&
      left.endRow >= right.startRow &&
      left.startColumn <= right.endColumn &&
      left.endColumn >= right.startColumn
    );
  }

  #styleFromIndex(index: number | undefined): CellStyle | undefined {
    if (index === undefined) return undefined;
    const xf = this.#workbook?.cellXfs?.[index];
    if (!xf) return undefined;
    return this.#mergeStyles(this.#styleFromStyleXf(xf.xfId), {
      font: xf.fontId === undefined ? undefined : this.#workbook?.fonts?.[xf.fontId],
      fill: xf.fillId === undefined ? undefined : this.#workbook?.fills?.[xf.fillId],
      border: xf.borderId === undefined ? undefined : this.#workbook?.borders?.[xf.borderId],
      numFmt: this.#numberFormatOf(xf.numFmtId),
      alignment: xf.alignment,
      quotePrefix: xf.quotePrefix,
      pivotButton: xf.pivotButton,
      applyProtection: xf.applyProtection,
      protection: xf.protection,
    });
  }

  #styleFromStyleXf(index: number | undefined, visited = new Set<number>()): CellStyle | undefined {
    if (index === undefined || visited.has(index)) return undefined;
    const xf = this.#workbook?.cellStyleXfs?.[index];
    if (!xf) return undefined;
    visited.add(index);
    return this.#mergeStyles(this.#styleFromStyleXf(xf.xfId, visited), {
      font:
        xf.font ?? (xf.fontIdRaw === undefined ? undefined : this.#workbook?.fonts?.[xf.fontIdRaw]),
      fill: xf.fill,
      border: xf.border,
      numFmt: xf.numFmt ?? this.#numberFormatOf(xf.numFmtId),
      alignment: xf.alignment,
      quotePrefix: xf.quotePrefix,
      pivotButton: xf.pivotButton,
      applyProtection: xf.applyProtection,
      protection: xf.protection,
    });
  }

  #styleValue(value: CellOptions["style"] | ColumnOptions["style"]): CellStyle | undefined {
    return typeof value === "number" ? this.#styleFromIndex(value) : value;
  }

  #mergeStyles(...styles: (CellStyle | undefined)[]): CellStyle | undefined {
    let merged: CellStyle | undefined;
    for (const style of styles) {
      if (!style) continue;
      if (!merged) {
        merged = { ...style };
        continue;
      }
      merged = {
        ...merged,
        ...style,
        ...(merged.font || style.font ? { font: { ...merged.font, ...style.font } } : {}),
        ...(merged.fill || style.fill ? { fill: { ...merged.fill, ...style.fill } } : {}),
        ...(merged.alignment || style.alignment
          ? { alignment: { ...merged.alignment, ...style.alignment } }
          : {}),
        ...(merged.border || style.border ? { border: { ...merged.border, ...style.border } } : {}),
        ...(merged.protection || style.protection
          ? { protection: { ...merged.protection, ...style.protection } }
          : {}),
      };
    }
    return merged;
  }

  #styleOf(
    cell: CellOptions,
    sheet: WorksheetOptions | null = this.activeSheet,
    rowNumber = this.#selected.row,
    column = this.#selected.column,
    row = sheet?.rows?.find((item, index) => (item.rowNumber ?? index + 1) === rowNumber),
  ): CellStyle | undefined {
    const columnStyle = sheet?.columns?.find(
      (item) => column >= item.min && column <= item.max,
    )?.style;
    return this.#mergeStyles(
      this.#styleValue(columnStyle),
      this.#styleValue(row?.style),
      this.#styleValue(cell.style),
    );
  }

  #conditionalStyleOf(
    sheet: WorksheetOptions,
    row: number,
    column: number,
    cell: CellOptions,
    base: CellStyle | undefined,
  ): CellStyle | undefined {
    const rules = (sheet.conditionalFormats ?? [])
      .filter((format) =>
        format.sqref.split(/\s+/).some((reference) => {
          const range = parseCellRange(reference);
          return (
            range !== undefined &&
            row >= range.startRow &&
            row <= range.endRow &&
            column >= range.startColumn &&
            column <= range.endColumn
          );
        }),
      )
      .flatMap((format) => format.rules)
      .sort(
        (left, right) =>
          (left.priority ?? Number.MAX_SAFE_INTEGER) - (right.priority ?? Number.MAX_SAFE_INTEGER),
      );
    let style = base;
    for (const rule of rules) {
      if (!this.#conditionalRuleMatches(rule, cell)) continue;
      const dxf = rule.dxfId === undefined ? undefined : this.#workbook?.dxfs?.[rule.dxfId];
      if (dxf) {
        style = this.#mergeStyles(style, {
          font: dxf.font,
          fill: dxf.fill,
          border: dxf.border,
          alignment: dxf.alignment,
          numFmt: typeof dxf.numFmt === "string" ? dxf.numFmt : dxf.numFmt?.formatCode,
        });
      }
      if (rule.stopIfTrue) break;
    }
    return style;
  }

  #conditionalRuleMatches(
    rule: NonNullable<WorksheetOptions["conditionalFormats"]>[number]["rules"][number],
    cell: CellOptions,
  ): boolean {
    const value = cell.value;
    const numericValue = typeof value === "number" ? value : Number(value);
    const formulaValue = (index: number): number | string | undefined => {
      const formula = rule.formulas?.[index]?.trim().replace(/^=/, "");
      if (!formula) return undefined;
      const numeric = Number(formula);
      return Number.isFinite(numeric) ? numeric : formula.replace(/^"|"$/g, "");
    };
    if (rule.type === "containsText") {
      const text = this.#displayOf(cell).toLocaleLowerCase();
      const expected = (rule.text ?? String(formulaValue(0) ?? "")).toLocaleLowerCase();
      if (!expected) return false;
      if (rule.operator === "notContains") return !text.includes(expected);
      if (rule.operator === "beginsWith") return text.startsWith(expected);
      if (rule.operator === "endsWith") return text.endsWith(expected);
      return text.includes(expected);
    }
    if (rule.type !== "cellIs" || !Number.isFinite(numericValue)) return false;
    const first = formulaValue(0);
    const second = formulaValue(1);
    if (typeof first !== "number") return false;
    switch (rule.operator) {
      case "lessThan":
        return numericValue < first;
      case "lessThanOrEqual":
        return numericValue <= first;
      case "equal":
        return numericValue === first;
      case "notEqual":
        return numericValue !== first;
      case "greaterThanOrEqual":
        return numericValue >= first;
      case "greaterThan":
        return numericValue > first;
      case "between":
        return typeof second === "number" && numericValue >= first && numericValue <= second;
      case "notBetween":
        return typeof second === "number" && (numericValue < first || numericValue > second);
      default:
        return false;
    }
  }

  #numberFormatOf(id: number | undefined): string | undefined {
    if (id === undefined) return undefined;
    const custom = this.#workbook?.numFmts?.find((item) => item.numFmtId === id)?.formatCode;
    return custom ?? builtInNumberFormat(id);
  }

  #columnSizeOf(width: number): number {
    return Math.max(24, Math.floor(((256 * width + Math.floor(128 / 7)) / 256) * 7));
  }

  #colorOf(color: CellColor | undefined, fallback: string): string {
    if (!color) return fallback;
    let hex: string | undefined;
    if (color.rgb) hex = color.rgb;
    else if (color.theme !== undefined) {
      const slot = EXCEL_THEME_SLOTS[color.theme];
      const themed = slot ? this.#workbook?.theme?.colorScheme?.[slot] : undefined;
      hex = typeof themed === "string" ? themed : themed?.lastClr;
    } else if (color.indexed !== undefined) {
      hex =
        this.#workbook?.colors?.indexedColors?.[color.indexed]?.rgb.slice(2) ??
        DEFAULT_INDEXED_COLORS[color.indexed];
      if (color.indexed === 64) hex = "000000";
      if (color.indexed === 65) hex = "FFFFFF";
    }
    if (!hex) return fallback;
    if (color.tint !== undefined && color.tint !== 0) hex = this.#tintColor(hex, color.tint);
    return `#${hex.length === 8 ? hex.slice(2) : hex}`;
  }

  #tintColor(value: string, tint: number): string {
    const hex = value.length === 8 ? value.slice(2) : value;
    const channels = [0, 2, 4].map((index) => Number.parseInt(hex.slice(index, index + 2), 16));
    const maximum = Math.max(...channels) / 255;
    const minimum = Math.min(...channels) / 255;
    let lightness = (maximum + minimum) / 2;
    let saturation = 0;
    let hue = 0;
    if (maximum !== minimum) {
      const delta = maximum - minimum;
      saturation = lightness > 0.5 ? delta / (2 - maximum - minimum) : delta / (maximum + minimum);
      if (maximum === channels[0]! / 255)
        hue =
          (channels[1]! / 255 - channels[2]! / 255) / delta + (channels[1]! < channels[2]! ? 6 : 0);
      else if (maximum === channels[1]! / 255)
        hue = (channels[2]! / 255 - channels[0]! / 255) / delta + 2;
      else hue = (channels[0]! / 255 - channels[1]! / 255) / delta + 4;
      hue /= 6;
    }
    lightness = tint < 0 ? lightness * (1 + tint) : lightness * (1 - tint) + tint;
    const hueToRgb = (p: number, q: number, t: number): number => {
      let adjusted = t;
      if (adjusted < 0) adjusted += 1;
      if (adjusted > 1) adjusted -= 1;
      if (adjusted < 1 / 6) return p + (q - p) * 6 * adjusted;
      if (adjusted < 1 / 2) return q;
      if (adjusted < 2 / 3) return p + (q - p) * (2 / 3 - adjusted) * 6;
      return p;
    };
    const rgb =
      saturation === 0
        ? [lightness, lightness, lightness]
        : (() => {
            const q =
              lightness < 0.5
                ? lightness * (1 + saturation)
                : lightness + saturation - lightness * saturation;
            const p = 2 * lightness - q;
            return [hueToRgb(p, q, hue + 1 / 3), hueToRgb(p, q, hue), hueToRgb(p, q, hue - 1 / 3)];
          })();
    return rgb
      .map((channel) =>
        Math.round(channel * 255)
          .toString(16)
          .padStart(2, "0"),
      )
      .join("")
      .toUpperCase();
  }

  #textColorOf(style: CellStyle | undefined): string {
    return this.#colorOf(style?.font?.color, "#242424");
  }

  #newCell(
    sheet: WorksheetOptions,
    row: RowOptions,
    column: number,
    reference: string,
  ): CellOptions {
    const columnStyle = sheet.columns?.find(
      (item) => column >= item.min && column <= item.max,
    )?.style;
    const style =
      row.style !== undefined && columnStyle !== undefined
        ? this.#mergeStyles(this.#styleValue(columnStyle), this.#styleValue(row.style))
        : (row.style ?? columnStyle);
    return style === undefined ? { reference } : { reference, style: structuredClone(style) };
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
      cell = this.#newCell(sheet, row, column, reference);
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

  #cellAtPoint(event: PointerPosition): { row: number; column: number } | null {
    const point = this.#pointOnWorksheet(event);
    if (!point) return null;
    const { x, y, localX, localY, metrics } = point;
    if (localX < metrics.rowHeaderWidth || localY < metrics.headerHeight) return null;
    const row = indexAtOffset(y, metrics.rowY, metrics.rowHeight, MAX_ROWS);
    const column = indexAtOffset(x, metrics.columnX, metrics.columnWidth, MAX_COLUMNS);
    return row === undefined || column === undefined ? null : { row, column };
  }

  #headerAtPoint(
    event: PointerPosition,
  ): { kind: "corner" | "row" | "column"; index: number } | null {
    if (!this.#headings) return null;
    const point = this.#pointOnWorksheet(event);
    if (!point) return null;
    const { x, y, localX, localY, metrics } = point;
    if (localX < metrics.rowHeaderWidth && localY < metrics.headerHeight)
      return { kind: "corner", index: 0 };
    if (localY < metrics.headerHeight && localX >= metrics.rowHeaderWidth) {
      const column = indexAtOffset(x, metrics.columnX, metrics.columnWidth, MAX_COLUMNS);
      return column === undefined ? null : { kind: "column", index: column };
    }
    if (localX < metrics.rowHeaderWidth && localY >= metrics.headerHeight) {
      const row = indexAtOffset(y, metrics.rowY, metrics.rowHeight, MAX_ROWS);
      return row === undefined ? null : { kind: "row", index: row };
    }
    return null;
  }

  #resizeHandleAtPoint(
    event: MouseEvent,
  ): { axis: "column" | "row"; index: number; size: number } | null {
    if (!this.#headings) return null;
    const point = this.#pointOnWorksheet(event);
    if (!point) return null;
    const { x, y, localX, localY, metrics } = point;

    if (localY < metrics.headerHeight && localX >= metrics.rowHeaderWidth) {
      const column = indexAtOffset(x, metrics.columnX, metrics.columnWidth, MAX_COLUMNS);
      if (column !== undefined && metrics.columnWidth(column) > 0) {
        const edge = metrics.columnX(column) + metrics.columnWidth(column);
        if (Math.abs(x - edge) <= RESIZE_HANDLE_SIZE)
          return { axis: "column", index: column, size: metrics.columnWidth(column) };
      }
    }
    if (localX < metrics.rowHeaderWidth && localY >= metrics.headerHeight) {
      const row = indexAtOffset(y, metrics.rowY, metrics.rowHeight, MAX_ROWS);
      if (row !== undefined && metrics.rowHeight(row) > 0) {
        const edge = metrics.rowY(row) + metrics.rowHeight(row);
        if (Math.abs(y - edge) <= RESIZE_HANDLE_SIZE)
          return { axis: "row", index: row, size: metrics.rowHeight(row) };
      }
    }
    return null;
  }

  #pointOnWorksheet(event: PointerPosition) {
    const surface = this.#surface;
    const sheet = this.activeSheet;
    if (!surface || !sheet) return null;
    const metrics = this.#metricsOf(sheet);
    const viewport = surface.viewport(metrics, frozenPaneOf(sheet, SHEET_BOUNDS), this.#zoom / 100);
    return { metrics, ...viewport.point(event.clientX, event.clientY) };
  }

  #setColumnWidth(sheet: WorksheetOptions, column: number, size: number): void {
    const width = Math.max(0, Number((size / 7 - 0.5).toFixed(2)));
    const columns: ColumnOptions[] = [];
    let applied = false;
    for (const definition of sheet.columns ?? []) {
      if (column < definition.min || column > definition.max) {
        columns.push(definition);
        continue;
      }
      if (definition.min < column) columns.push({ ...definition, max: column - 1 });
      const target: ColumnOptions = {
        ...definition,
        min: column,
        max: column,
        width,
        customWidth: true,
      };
      delete target.widthRaw;
      columns.push(target);
      if (column < definition.max) columns.push({ ...definition, min: column + 1 });
      applied = true;
    }
    if (!applied) columns.push({ min: column, max: column, width, customWidth: true });
    sheet.columns = columns;
  }

  #setRowHeight(sheet: WorksheetOptions, rowNumber: number, size: number): void {
    const height = Number(((size * 72) / 96).toFixed(2));
    const rows = (sheet.rows ??= []);
    const row = rows.find((item, index) => (item.rowNumber ?? index + 1) === rowNumber);
    if (row) {
      row.height = height;
      row.customHeight = true;
      return;
    }
    rows.push({ rowNumber, height, customHeight: true });
  }

  #axisSpans(ranges: CellRange[], axis: WorksheetAxis): { start: number; end: number }[] {
    const selected = ranges
      .map((range) =>
        axis === "row"
          ? { start: range.startRow, end: range.endRow }
          : { start: range.startColumn, end: range.endColumn },
      )
      .sort((left, right) => left.start - right.start);
    const merged: { start: number; end: number }[] = [];
    for (const range of selected) {
      const previous = merged.at(-1);
      if (previous && range.start <= previous.end + 1)
        previous.end = Math.max(previous.end, range.end);
      else merged.push({ ...range });
    }
    return merged;
  }

  #setAxisHidden(axis: "row" | "column", hidden: boolean): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    const before = structuredClone(sheet);
    const merged = this.#axisSpans([this.#selectionRange(), ...this.#additionalSelections], axis);

    if (axis === "row" && !hidden) {
      const format = sheet.sheetFormat === false ? {} : { ...sheet.sheetFormat };
      delete format.zeroHeight;
      sheet.sheetFormat = Object.keys(format).length ? format : undefined;
      for (const row of sheet.rows ?? []) delete row.hidden;
    } else if (axis === "column" && !hidden) {
      sheet.columns = (sheet.columns ?? []).map((column) => {
        const next = { ...column };
        delete next.hidden;
        return next;
      });
    } else if (axis === "row") {
      const bounds = SHEET_BOUNDS;
      const allRowsSelected = merged.some((range) => range.start === 1 && range.end >= bounds.rows);
      if (allRowsSelected) {
        const format = sheet.sheetFormat === false ? {} : { ...sheet.sheetFormat };
        format.zeroHeight = true;
        sheet.sheetFormat = format;
        for (const row of sheet.rows ?? []) row.hidden = true;
      } else {
        const rows = (sheet.rows ??= []);
        const rowsByNumber = new Map(
          rows.map((row, index) => [row.rowNumber ?? index + 1, row] as const),
        );
        for (const range of merged) {
          for (let rowNumber = range.start; rowNumber <= range.end; rowNumber += 1) {
            let row = rowsByNumber.get(rowNumber);
            if (!row) {
              row = { rowNumber, hidden: true };
              rows.push(row);
              rowsByNumber.set(rowNumber, row);
            } else row.hidden = true;
          }
        }
      }
    } else {
      for (const range of merged) {
        for (let column = range.start; column <= range.end; column += 1)
          this.#setColumnHidden(sheet, column);
      }
    }

    if (JSON.stringify(before) === JSON.stringify(sheet)) return;
    if (hidden) {
      const bounds = SHEET_BOUNDS;
      const metrics = this.#metricsOf(sheet);
      if (
        axis === "row" &&
        merged.some((range) => this.#selected.row >= range.start && this.#selected.row <= range.end)
      ) {
        const next = merged.at(-1)!.end + 1;
        const previous = merged[0]!.start - 1;
        const row = next <= bounds.rows && metrics.rowHeight(next) > 0 ? next : previous;
        if (row >= 1) this.#selected = { ...this.#selected, row };
      } else if (
        axis === "column" &&
        merged.some(
          (range) => this.#selected.column >= range.start && this.#selected.column <= range.end,
        )
      ) {
        const next = merged.at(-1)!.end + 1;
        const previous = merged[0]!.start - 1;
        const column = next <= bounds.columns && metrics.columnWidth(next) > 0 ? next : previous;
        if (column >= 1) this.#selected = { ...this.#selected, column };
      }
      this.#selected = this.#selectionOf(this.#selected);
      this.#selectionEnd = { ...this.#selected };
      this.#selectionOverride = null;
      this.#additionalSelections = [];
    }
    this.#recordWorksheetChange(sheet, before);
  }

  #insertAxis(axis: WorksheetAxis): void {
    this.#changeAxis(axis, "insert");
  }

  #deleteAxis(axis: WorksheetAxis): void {
    this.#changeAxis(axis, "delete");
  }

  #changeAxis(axis: WorksheetAxis, operation: StructureChange["operation"]): void {
    const workbook = this.#workbook;
    const sheet = this.activeSheet;
    if (!workbook || !sheet || this.#activeEditor) return;
    const selection = this.#selectionRange();
    const at = axis === "row" ? selection.startRow : selection.startColumn;
    const end = axis === "row" ? selection.endRow : selection.endColumn;
    const count = end - at + 1;
    const limit = axis === "row" ? MAX_ROWS : MAX_COLUMNS;
    if (operation === "insert" && limit - end < count) {
      this.#showError("Cannot insert beyond the worksheet limit.");
      return;
    }
    if (sheet.protection?.sheet) {
      const locked =
        operation === "insert"
          ? axis === "row"
            ? sheet.protection.insertRows
            : sheet.protection.insertColumns
          : axis === "row"
            ? sheet.protection.deleteRows
            : sheet.protection.deleteColumns;
      if (locked !== false) {
        this.#showError("This worksheet is protected against structural edits.");
        return;
      }
      const affected =
        axis === "row"
          ? { startRow: at, endRow: end, startColumn: 1, endColumn: MAX_COLUMNS }
          : { startColumn: at, endColumn: end, startRow: 1, endRow: MAX_ROWS };
      if (operation === "delete" && this.#containsLockedCells(sheet, affected)) {
        this.#showError("Cannot delete rows or columns containing locked cells.");
        return;
      }
    }
    const before = this.#captureStructureSnapshot(workbook);
    const previousSelected = { ...this.#selected };
    const change: StructureChange = { axis, at, count, operation };
    try {
      this.#assertStructureChangeSupported(sheet, change);
      transformWorkbookReferences(workbook, sheet, change);
      transformWorksheetOptions(sheet, change);
    } catch (error) {
      this.#restoreWorkbook(before);
      this.#showError(
        error instanceof Error
          ? error.message
          : "This worksheet structure cannot be changed safely.",
      );
      return;
    }
    const position = operation === "insert" ? at : Math.min(at, limit - count);
    this.#selected =
      axis === "row"
        ? { row: position, column: this.#selected.column }
        : { row: this.#selected.row, column: position };
    this.#selected = this.#selectionOf(this.#selected);
    this.#selectionEnd = { ...this.#selected };
    this.#selectionOverride = null;
    this.#additionalSelections = [];
    const edit: StructureEdit = {
      kind: "structure",
      before,
      after: this.#captureStructureSnapshot(workbook),
      previousSelected,
      nextSelected: { ...this.#selected },
    };
    this.#history.push(edit);
    this.#redo = [];
    this.#recalculate(true);
    this.#render();
    this.#dispatch("docen:change");
  }

  #activeCellRange(): CellRange {
    const { row, column } = this.#selected;
    return { startRow: row, endRow: row, startColumn: column, endColumn: column };
  }

  #rejectLockedEdit(sheet: WorksheetOptions, ranges: CellRange[]): boolean {
    if (
      !sheet.protection?.sheet ||
      !ranges.some((range) => this.#containsLockedCells(sheet, range))
    )
      return false;
    this.#discardCellEdit();
    this.#updateFormulaBar();
    this.#showError(workbookText("Cannot change a locked cell on a protected worksheet.", this));
    return true;
  }

  #containsLockedCells(sheet: WorksheetOptions, range: CellRange): boolean {
    const {
      startColumn: firstColumn,
      endColumn: lastColumn,
      startRow: firstRow,
      endRow: lastRow,
    } = range;
    const lockOf = (style: CellOptions["style"]): boolean | undefined => {
      const resolved = this.#styleValue(style);
      return resolved?.applyProtection === false ? undefined : resolved?.protection?.locked;
    };
    const defaultLock = lockOf(0) ?? true;
    const columnLocks = new Uint8Array(lastColumn - firstColumn + 1).fill(Number(defaultLock));
    for (const column of sheet.columns ?? []) {
      const left = Math.max(firstColumn, column.min);
      const right = Math.min(lastColumn, column.max);
      if (left <= right)
        columnLocks.fill(
          Number(lockOf(column.style) ?? defaultLock),
          left - firstColumn,
          right - firstColumn + 1,
        );
    }
    const lockedColumns = columnLocks.reduce((count, locked) => count + locked, 0);
    let existingRows = 0;
    for (const [index, row] of (sheet.rows ?? []).entries()) {
      const number = row.rowNumber ?? index + 1;
      if (number < firstRow || number > lastRow) continue;
      existingRows++;
      const rowLock = lockOf(row.style);
      let locked = rowLock === undefined ? lockedColumns : Number(rowLock) * columnLocks.length;
      for (const [cellIndex, cell] of (row.cells ?? []).entries()) {
        const column = cell.reference ? parseA1Cell(cell.reference)?.col : cellIndex + 1;
        if (column === undefined || column < firstColumn || column > lastColumn) continue;
        const cellLock = lockOf(cell.style);
        if (cellLock !== undefined)
          locked += Number(cellLock) - Number(rowLock ?? columnLocks[column - firstColumn]);
      }
      if (locked > 0) return true;
    }
    return lockedColumns > 0 && existingRows < lastRow - firstRow + 1;
  }

  #assertStructureChangeSupported(sheet: WorksheetOptions, change: StructureChange): void {
    const selection = this.#selectionRange();
    const selected =
      change.axis === "row"
        ? { start: selection.startRow, end: selection.endRow }
        : { start: selection.startColumn, end: selection.endColumn };
    for (const merge of sheet.mergeCells ?? []) {
      const range = parseCellRange(merge.ref);
      if (!range) continue;
      const merged =
        change.axis === "row"
          ? { start: range.startRow, end: range.endRow }
          : { start: range.startColumn, end: range.endColumn };
      const overlap = selected.start <= merged.end && selected.end >= merged.start;
      if (!overlap) continue;
      const selectedContainsMerge = selected.start <= merged.start && selected.end >= merged.end;
      const mergeContainsSelection = merged.start <= selected.start && merged.end >= selected.end;
      if (!selectedContainsMerge && !mergeContainsSelection)
        throw new Error("The selection intersects only part of a merged range.");
      if (change.operation === "delete" && !selectedContainsMerge)
        throw new Error("Cannot delete only part of a merged range.");
    }
    for (const table of sheet.tables ?? []) {
      const range = parseCellRange(table.ref);
      if (!range) continue;
      const tableRange =
        change.axis === "row"
          ? { start: range.startRow, end: range.endRow }
          : { start: range.startColumn, end: range.endColumn };
      const overlaps = selected.start <= tableRange.end && selected.end >= tableRange.start;
      if (!overlaps) continue;
      const coversTable = selected.start <= tableRange.start && selected.end >= tableRange.end;
      const tableContainsSelection =
        tableRange.start <= selected.start && tableRange.end >= selected.end;
      if (
        change.axis === "column" &&
        change.operation === "insert" &&
        selected.start > tableRange.start &&
        selected.start <= tableRange.end
      )
        throw new Error("Cannot insert columns inside a table.");
      if (
        change.axis === "column" &&
        change.operation === "delete" &&
        tableContainsSelection &&
        !coversTable
      )
        throw new Error("Cannot delete only part of a table's columns.");
      if (change.operation === "delete" && !coversTable && !tableContainsSelection)
        throw new Error("Cannot delete only part of a table range.");
      if (
        change.operation === "delete" &&
        coversTable &&
        table.headerRowCount !== 0 &&
        selected.start <= tableRange.start
      )
        throw new Error("Cannot delete a table header row without deleting the table.");
    }
    for (const row of sheet.rows ?? [])
      for (const cell of row.cells ?? []) {
        if (!cell.formula || typeof cell.formula === "string" || cell.formula.type !== "array")
          continue;
        if (!cell.formula.reference) continue;
        const range = parseCellRange(cell.formula.reference);
        if (!range) continue;
        const formulaRange =
          change.axis === "row"
            ? { start: range.startRow, end: range.endRow }
            : { start: range.startColumn, end: range.endColumn };
        const overlaps = selected.start <= formulaRange.end && selected.end >= formulaRange.start;
        if (!overlaps) continue;
        const coversFormula =
          selected.start <= formulaRange.start && selected.end >= formulaRange.end;
        if (!coversFormula) throw new Error("Cannot structurally change part of an array formula.");
        if (
          change.operation === "delete" &&
          selected.start <= formulaRange.start &&
          selected.end >= formulaRange.end
        )
          throw new Error("Cannot delete an array formula range.");
      }
    if (change.operation === "delete") {
      const deletedEnd = change.at + change.count - 1;
      for (const row of sheet.rows ?? [])
        for (const cell of row.cells ?? [])
          if (
            cell.formula &&
            typeof cell.formula === "object" &&
            cell.formula.type === "array" &&
            cell.formula.reference
          ) {
            const range = parseCellRange(cell.formula.reference);
            if (!range) continue;
            const start = change.axis === "row" ? range.startRow : range.startColumn;
            const end = change.axis === "row" ? range.endRow : range.endColumn;
            if (change.at <= end && deletedEnd >= start && (change.at > start || deletedEnd < end))
              throw new Error("Cannot delete part of an array formula range.");
          }
    }
  }

  #setColumnHidden(sheet: WorksheetOptions, column: number): void {
    const next: ColumnOptions[] = [];
    let covered = false;
    for (const definition of sheet.columns ?? []) {
      if (column < definition.min || column > definition.max) {
        next.push(definition);
        continue;
      }
      if (definition.min < column) next.push({ ...definition, max: column - 1 });
      const hidden: ColumnOptions = { ...definition, min: column, max: column, hidden: true };
      next.push(hidden);
      if (column < definition.max) next.push({ ...definition, min: column + 1 });
      covered = true;
    }
    if (!covered) next.push({ min: column, max: column, hidden: true });
    sheet.columns = next;
  }

  #autoFitAxis(axis: "column" | "row", index: number): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    if (this.#activeEditor) this.#commitCellEdit(this.#activeEditor);
    const before = structuredClone(sheet);
    const measureContext = document.createElement("canvas").getContext("2d");
    const measure = (text: string, style: CellStyle | undefined): number => {
      const fontSize = ptToPx(style?.font?.size ?? 11);
      const fontFamily = style?.font?.font ?? "Arial";
      const fontWeight = style?.font?.bold ? "bold " : "";
      const fontStyle = style?.font?.italic ? "italic " : "";
      if (measureContext) {
        measureContext.font = `${fontStyle}${fontWeight}${fontSize}px ${fontFamily}`;
        return measureContext.measureText(text).width;
      }
      return text.length * fontSize * 0.55;
    };
    const richLinesOf = (cell: CellOptions, style: CellStyle | undefined, width: number) => {
      const text = this.#displayOf(cell, style);
      const richText = richTextOf(cell);
      const runs =
        richText?.runs?.length && richText.runs.map((run) => run.text).join("") === text
          ? richText.runs
          : [{ text }];
      return richTextLinesOf(
        runs,
        {
          fontSize: ptToPx(style?.font?.size ?? 11),
          fontFamily: style?.font?.font,
          fontWeight: style?.font?.bold ? "bold" : "normal",
          fontStyle: style?.font?.italic ? "italic" : "normal",
          fill: this.#textColorOf(style),
        },
        width,
        style?.alignment?.wrapText === true,
        (color, fallback) => this.#colorOf(color, fallback),
        (value, segment) => {
          if (measureContext) {
            measureContext.font = `${segment.fontStyle} ${segment.fontWeight} ${segment.fontSize}px ${segment.fontFamily ?? "Arial"}`;
            return measureContext.measureText(value).width;
          }
          return value.length * segment.fontSize * 0.55;
        },
      );
    };

    if (axis === "column") {
      let width = measure(columnToLetter(index), undefined) + 14;
      for (const [rowIndex, row] of (sheet.rows ?? []).entries()) {
        const rowNumber = row.rowNumber ?? rowIndex + 1;
        const cell = row.cells?.find((entry, cellIndex) => {
          const position = entry.reference
            ? parseA1Cell(entry.reference)
            : { row: rowNumber, col: cellIndex + 1 };
          return position?.col === index;
        });
        if (!cell) continue;
        const style = this.#styleOf(cell, sheet, rowNumber, index);
        if (style?.alignment?.wrapText) continue;
        const lines = richLinesOf(cell, style, Number.POSITIVE_INFINITY);
        for (const line of lines) width = Math.max(width, line.width + 14);
      }
      this.#setColumnWidth(
        sheet,
        index,
        Math.min(MAX_COLUMN_SIZE, Math.max(MIN_COLUMN_SIZE, width)),
      );
    } else {
      const metrics = this.#metricsOf(sheet);
      let height = 12;
      const row = sheet.rows?.find(
        (entry, rowIndex) => (entry.rowNumber ?? rowIndex + 1) === index,
      );
      for (const [cellIndex, cell] of (row?.cells ?? []).entries()) {
        const position = cell.reference ? parseA1Cell(cell.reference) : undefined;
        const column = position?.col ?? cellIndex + 1;
        const style = this.#styleOf(cell, sheet, index, column);
        const columnWidth = Math.max(MIN_COLUMN_SIZE, metrics.columnWidth(column) - 14);
        const lines = richLinesOf(cell, style, columnWidth);
        const textHeight = lines.reduce((total, line) => total + line.height, 0);
        height = Math.max(height, textHeight + 6);
      }
      this.#setRowHeight(sheet, index, Math.min(MAX_ROW_SIZE, Math.max(MIN_ROW_SIZE, height)));
    }

    const after = structuredClone(sheet);
    if (JSON.stringify(before) === JSON.stringify(after)) return;
    this.#history.push({
      kind: "worksheet",
      sheet,
      before,
      after,
      previousSelected: { ...this.#selected },
      nextSelected: { ...this.#selected },
    });
    this.#redo = [];
    this.#render();
    this.#dispatch("docen:change");
  }

  #hyperlinkOf(cell: {
    row: number;
    column: number;
  }): NonNullable<WorksheetOptions["hyperlinks"]>[number] | undefined {
    const reference = this.#referenceOf(cell.row, cell.column);
    return this.activeSheet?.hyperlinks?.find((hyperlink) => hyperlink.cell === reference);
  }

  #followHyperlink(hyperlink: NonNullable<WorksheetOptions["hyperlinks"]>[number]): void {
    if (hyperlink.location) {
      const separator = hyperlink.location.lastIndexOf("!");
      const sheetName =
        separator < 0
          ? undefined
          : hyperlink.location.slice(0, separator).replace(/^'|'$/g, "").replace(/''/g, "'");
      const address = separator < 0 ? hyperlink.location : hyperlink.location.slice(separator + 1);
      const targetSheetIndex = sheetName
        ? this.#workbook?.worksheets?.findIndex(
            (sheet) => sheet.name?.toLocaleLowerCase() === sheetName.toLocaleLowerCase(),
          )
        : this.#sheetIndex;
      const target = parseA1Cell(address);
      if (target && targetSheetIndex !== undefined && targetSheetIndex >= 0) {
        if (targetSheetIndex !== this.#sheetIndex) this.#selectSheet(targetSheetIndex);
        this.#selected = this.#selectionOf({ row: target.row, column: target.col });
        this.#selectionEnd = { ...this.#selected };
        this.#updateSelection();
        return;
      }
    }
    if (!hyperlink.url) return;
    let url: URL;
    try {
      url = new URL(hyperlink.url, document.baseURI);
    } catch {
      return;
    }
    if (["http:", "https:", "mailto:"].includes(url.protocol))
      window.open(url.href, "_blank", "noopener,noreferrer");
  }

  #referenceOf(row: number, column: number): string {
    return `${columnToLetter(column)}${row}`;
  }

  #selectedReference(): string {
    return this.#referenceOf(this.#selected.row, this.#selected.column);
  }

  #selectionReference(): string {
    return [this.#selectionRange(), ...this.#additionalSelections]
      .map((range) => {
        const start = this.#referenceOf(range.startRow, range.startColumn);
        const end = this.#referenceOf(range.endRow, range.endColumn);
        return start === end ? start : `${start}:${end}`;
      })
      .join(",");
  }

  #ribbonColor(value: ColorValue): CellColor {
    if (typeof value !== "string") {
      const slot = value.themeColor.replace("background", "light").replace("text", "dark");
      const theme = EXCEL_THEME_SLOTS.findIndex((key) => key === slot);
      if (theme >= 0 && this.#workbook?.theme?.colorScheme?.[EXCEL_THEME_SLOTS[theme]!]) {
        if (value.themeTint) return { theme, tint: Number.parseInt(value.themeTint, 16) / 255 };
        if (value.themeShade)
          return { theme, tint: Number.parseInt(value.themeShade, 16) / 255 - 1 };
        return { theme };
      }
      value = value.val;
    }
    const hex = value.replace(/^#/, "").toUpperCase();
    return { rgb: hex.length === 6 ? `FF${hex}` : hex };
  }

  #setZoom(value: number): void {
    const next = Math.max(10, Math.min(500, Math.round(value)));
    if (next === this.#zoom) return;
    this.#zoom = next;
    this.#updateSheetView("zoomScale", next);
    this.#render();
  }

  #syncViewFromSheet(): void {
    const view = this.activeSheet?.sheetView;
    this.#gridlines = view?.showGridLines ?? true;
    this.#headings = view?.showRowColHeaders ?? true;
    this.#zoom = Math.max(10, Math.min(500, Math.round(view?.zoomScale ?? 100)));
    this.#restoreSheetScroll = true;
  }

  #saveSheetScroll(): void {
    const sheet = this.activeSheet;
    const surface = this.#surface;
    if (!sheet || !surface || this.#restoreSheetScroll) return;
    const frozen = frozenPaneOf(sheet, SHEET_BOUNDS);
    const origin = surface.scrollOrigin(this.#metricsOf(sheet), frozen, this.#zoom / 100);
    if (!origin) return;
    const reference = this.#referenceOf(origin.row, origin.column);
    if (sheet.freezePanes && (frozen.rows || frozen.columns))
      sheet.freezePanes.topLeftCell = reference;
    else sheet.sheetView = { ...sheet.sheetView, topLeftCell: reference };
  }

  #updatePageLayout(mutator: (sheet: WorksheetOptions) => void, restoreScroll = false): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    if (restoreScroll) this.#saveSheetScroll();
    const before = structuredClone(sheet);
    mutator(sheet);
    if (restoreScroll) {
      const previousPane = frozenPaneOf(before, SHEET_BOUNDS);
      const pane = frozenPaneOf(sheet, SHEET_BOUNDS);
      if (pane.rows !== previousPane.rows || pane.columns !== previousPane.columns) {
        Object.assign(
          sheet,
          writeSheetSelection(
            { ...sheet, selection: undefined },
            this.#selected,
            this.#selectedReference(),
            this.#selectionReference().replaceAll(",", " "),
          ),
        );
      }
    }
    const after = structuredClone(sheet);
    if (JSON.stringify(before) === JSON.stringify(after)) return;
    this.#history.push({
      kind: "worksheet",
      sheet,
      before,
      after,
      restoreScroll,
      previousSelected: { ...this.#selected },
      nextSelected: { ...this.#selected },
    });
    this.#redo = [];
    if (restoreScroll) this.#restoreSheetScroll = true;
    this.#render();
    this.#dispatch("docen:change");
  }

  #setFreezePanes(mode: "freeze" | "top-row" | "first-column" | "unfreeze"): void {
    if (mode === "unfreeze") {
      this.#updatePageLayout((sheet) => {
        delete sheet.freezePanes;
      }, true);
      return;
    }
    const row = mode === "top-row" ? 1 : mode === "freeze" ? this.#selected.row - 1 : 0;
    const column = mode === "first-column" ? 1 : mode === "freeze" ? this.#selected.column - 1 : 0;
    if (row === 0 && column === 0) return;
    const activePane = row > 0 ? (column > 0 ? "bottomRight" : "bottomLeft") : "topRight";
    this.#updatePageLayout((sheet) => {
      sheet.freezePanes = {
        ...(row > 0 ? { row } : {}),
        ...(column > 0 ? { col: column } : {}),
        topLeftCell: this.#referenceOf(row + 1, column + 1),
        activePane,
        activePanePresent: true,
        state: "frozen",
        statePresent: true,
      };
    }, true);
    this.#updateSelection(true, true);
  }

  #updateSheetView<Key extends "showGridLines" | "showRowColHeaders" | "zoomScale">(
    key: Key,
    value: NonNullable<SheetViewOptions[Key]>,
  ): void {
    const sheet = this.activeSheet;
    if (!sheet) return;
    sheet.sheetView = { ...sheet.sheetView, [key]: value };
    this.#dispatch("docen:change");
  }

  #recalculate(preserveUnavailable = false): void {
    if (!this.#workbook) return;
    const snapshots = preserveUnavailable ? this.#formulaCacheSnapshots() : [];
    const calculation = calculateWorkbookFormulas(this.#workbook);
    if (!preserveUnavailable) return;
    const results = new Map(
      calculation.results.map((result) => [`${result.sheet}!${result.reference}`, result.value]),
    );
    const failures = new Set(
      calculation.failures.map((failure) => `${failure.sheet}!${failure.reference}`),
    );
    for (const snapshot of snapshots) {
      if (results.has(snapshot.key) && !failures.has(snapshot.key)) continue;
      if (snapshot.value === undefined) delete snapshot.cell.value;
      else snapshot.cell.value = structuredClone(snapshot.value);
      if (snapshot.error === undefined) delete snapshot.cell.error;
      else snapshot.cell.error = snapshot.error;
    }
  }

  #formulaCacheSnapshots(): FormulaCacheSnapshot[] {
    return (this.#workbook?.worksheets ?? []).flatMap((sheet, sheetIndex) => {
      const sheetName = sheet.name ?? `Sheet${sheetIndex + 1}`;
      return (sheet.rows ?? []).flatMap((row, rowIndex) => {
        const rowNumber = row.rowNumber ?? rowIndex + 1;
        return (row.cells ?? []).flatMap((cell, cellIndex) => {
          if (!cell.formula) return [];
          const reference = cell.reference ?? `${columnToLetter(cellIndex + 1)}${rowNumber}`;
          return [
            {
              cell,
              key: `${sheetName}!${reference}`,
              value: structuredClone(cell.value),
              ...(cell.error === undefined ? {} : { error: cell.error }),
            },
          ];
        });
      });
    });
  }

  #entryOf(cell: CellOptions): string {
    return cellEntry(cell, this.#workbook?.properties?.date1904 === true);
  }

  #displayOf(cell: CellOptions, style?: CellStyle): string {
    return displayCell(cell, style, this.#workbook?.properties?.date1904 === true);
  }

  #applyEntry(cell: CellOptions, entry: string, preserveSharedFormula = false): void {
    const reference = cell.reference ?? this.#selectedReference();
    const value = entry.trim();
    if (value.startsWith("=")) {
      cell.reference = reference;
      if (typeof cell.formula === "object") {
        const formula = { ...cell.formula, formula: value.slice(1) };
        if (formula.type === "shared" && !preserveSharedFormula) {
          formula.type = "normal";
          delete formula.sharedIndex;
        }
        cell.formula = formula;
      } else cell.formula = value.slice(1);
      delete cell.value;
      delete cell.error;
      delete cell.valueRaw;
      delete cell.inlineValueRaw;
      delete cell.cachedValueTypeRaw;
      delete cell.typeRaw;
      delete cell.inline;
      return;
    }
    delete cell.formula;
    delete cell.valueRaw;
    delete cell.inlineValueRaw;
    delete cell.cachedValueTypeRaw;
    delete cell.error;
    delete cell.typeRaw;
    delete cell.inline;
    delete cell.sharedIndex;
    cell.reference = reference;
    if (value === "") {
      delete cell.value;
      return;
    }
    if (value === "TRUE") {
      cell.value = true;
      return;
    }
    if (value === "FALSE") {
      cell.value = false;
      return;
    }
    const number = Number(value);
    cell.value = Number.isFinite(number) ? number : entry;
  }

  #isArrayFormulaFollower(sheet: WorksheetOptions, row: number, column: number): boolean {
    for (const rowOptions of sheet.rows ?? []) {
      for (const cell of rowOptions.cells ?? []) {
        if (!cell.formula || typeof cell.formula !== "object") continue;
        if (cell.formula.type !== "array" || !cell.formula.reference) continue;
        const range = parseCellRange(cell.formula.reference);
        if (!range || !this.#contains(range, row, column)) continue;
        return row !== range.startRow || column !== range.startColumn;
      }
    }
    return false;
  }

  #dissolveSharedFormulaGroup(sheet: WorksheetOptions, sharedIndex: number): void {
    const members: { cell: CellOptions; row: number; column: number }[] = [];
    for (const [rowIndex, rowOptions] of (sheet.rows ?? []).entries()) {
      const rowNumber = rowOptions.rowNumber ?? rowIndex + 1;
      for (const [cellIndex, cell] of (rowOptions.cells ?? []).entries()) {
        const formula = cell.formula;
        if (
          !formula ||
          typeof formula !== "object" ||
          formula.type !== "shared" ||
          formula.sharedIndex !== sharedIndex
        )
          continue;
        const position = parseA1Cell(cell.reference ?? this.#referenceOf(rowNumber, cellIndex + 1));
        if (position) members.push({ cell, row: position.row, column: position.col });
      }
    }
    const master = members.find(
      ({ cell }) =>
        typeof cell.formula === "object" &&
        cell.formula !== null &&
        cell.formula.type === "shared" &&
        cell.formula.formula !== "",
    );
    if (!master || typeof master.cell.formula !== "object" || !master.cell.formula.formula) return;
    const source = master.cell.formula.formula;
    for (const member of members) {
      if (typeof member.cell.formula !== "object") continue;
      const formula = {
        ...member.cell.formula,
        type: "normal" as const,
        formula:
          member.row === master.row && member.column === master.column
            ? source
            : shiftOfficeFormula(source, {
                rows: member.row - master.row,
                columns: member.column - master.column,
              }),
      };
      delete formula.sharedIndex;
      member.cell.formula = formula;
    }
  }

  #hasArrayFormulaFollower(sheet: WorksheetOptions, selection: CellRange): boolean {
    for (const rowOptions of sheet.rows ?? []) {
      for (const cell of rowOptions.cells ?? []) {
        if (!cell.formula || typeof cell.formula !== "object") continue;
        if (cell.formula.type !== "array" || !cell.formula.reference) continue;
        const formulaRange = parseCellRange(cell.formula.reference);
        if (!formulaRange || !this.#rangesOverlap(formulaRange, selection)) continue;
        const startRow = Math.max(formulaRange.startRow, selection.startRow);
        const endRow = Math.min(formulaRange.endRow, selection.endRow);
        const startColumn = Math.max(formulaRange.startColumn, selection.startColumn);
        const endColumn = Math.min(formulaRange.endColumn, selection.endColumn);
        if (startRow !== endRow || startColumn !== endColumn) return true;
        if (startRow !== formulaRange.startRow || startColumn !== formulaRange.startColumn)
          return true;
      }
    }
    return false;
  }

  #rejectArrayFormulaEdit(): void {
    this.#discardCellEdit();
    this.#render();
    this.#showError("Cannot change part of an array formula.");
  }

  #dispatch(name: "docen:ready" | "docen:change"): void {
    if (name === "docen:change" && this.#clipboard?.cut) this.#clipboard = null;
    this.dispatchEvent(
      new CustomEvent(name, {
        bubbles: true,
        composed: true,
        detail: name === "docen:change" ? { dirty: true } : undefined,
      }),
    );
  }

  #showError(error: unknown): void {
    const status = this.shadowRoot?.querySelector<HTMLElement>("docen-status-bar");
    status?.setAttribute("message", error instanceof Error ? error.message : String(error));
  }

  #scrollCellIntoView(cell: { row: number; column: number }): void {
    const surface = this.#surface;
    const sheet = this.activeSheet;
    if (!surface || !sheet) return;
    surface
      .viewport(this.#metricsOf(sheet), frozenPaneOf(sheet, SHEET_BOUNDS), this.#zoom / 100)
      .scrollIntoView(cell.row, cell.column);
  }

  #updateSelection(ensureVisible = true, preserveSelectionOverride = false): void {
    this.#lastSelectAllRange = null;
    if (!preserveSelectionOverride) this.#selectionOverride = null;
    if (this.#surface && this.activeSheet) {
      if (ensureVisible) this.#scrollCellIntoView(this.#selected);
      this.#renderGrid(this.activeSheet);
    }
    this.#updateFormulaBar();
    this.#updateSelectionStatus();
    this.#syncRibbonState();
    this.#syncCommentsPane();
  }

  #updateSelectionStatus(): void {
    const status = this.shadowRoot?.querySelector<HTMLElement>("docen-status-bar");
    if (!status) return;
    const sheet = this.activeSheet;
    const selection = sheet
      ? `${sheet.name ?? "Sheet"} · ${this.#selectionReference()}`
      : workbookText("Open an XLSX workbook", status);
    status.setAttribute(
      "message",
      this.#endMode ? `${workbookText("End Mode", status)} · ${selection}` : selection,
    );
  }

  #formulaField(): HTMLTextAreaElement | null | undefined {
    return this.shadowRoot?.querySelector<HTMLTextAreaElement>('[data-role="formula"]');
  }

  #syncCellDraft = (value = this.#activeEditor?.value): void => {
    if (this.#formulaReference && this.#formulaReference.value !== value)
      this.#clearFormulaReference();
    const formula = this.#formulaField();
    if (formula && value !== undefined && formula.value !== value) formula.value = value;
  };

  #updateFormulaBar(): void {
    const input = this.#formulaField();
    if (input && this.#formulaOrigin === undefined) {
      const cell = this.#cellOf(this.activeSheet, this.#selected.row, this.#selected.column);
      input.value = this.#activeEditor?.value ?? this.#entryOf(cell);
    }
    const name = this.shadowRoot?.querySelector<HTMLInputElement>('[data-role="name"]');
    if (name) name.value = this.#selectionReference();
  }

  #toggleFormulaBar(): void {
    const formula = this.shadowRoot?.querySelector<HTMLTextAreaElement>('[data-role="formula"]');
    const button = this.shadowRoot?.querySelector<HTMLButtonElement>(
      '[data-action="toggle-formula-bar"]',
    );
    const panel = this.shadowRoot?.querySelector<HTMLElement>('[data-role="formula-panel"]');
    if (!formula || !button || !panel) return;
    const expanded = button.getAttribute("aria-expanded") !== "true";
    button.setAttribute("aria-expanded", String(expanded));
    button.setAttribute(
      "aria-label",
      workbookText(expanded ? "Collapse formula bar" : "Expand formula bar", button),
    );
    button.textContent = expanded ? "^" : "v";
    panel.dataset.expanded = String(expanded);
    if (expanded) formula.focus();
  }

  #updateHistoryButtons(): void {
    const save = this.shadowRoot?.querySelector<HTMLElement>('[data-action="save"]');
    const undo = this.shadowRoot?.querySelector<HTMLElement>('[data-action="undo"]');
    const redo = this.shadowRoot?.querySelector<HTMLElement>('[data-action="redo"]');
    save?.toggleAttribute("disabled", !this.#workbook);
    undo?.toggleAttribute("disabled", this.#history.length === 0);
    redo?.toggleAttribute("disabled", this.#redo.length === 0);
  }
}

export default DocenWorkbook;
