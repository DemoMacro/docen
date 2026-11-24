import type { CategoryPointOptions, ChartValue } from "@docen/pptx";
import { FASTElement, css, customElement, html, observable, ref } from "@microsoft/fast-element";

import {
  coordinatePositions,
  MAX_COORDINATE_GAP,
  type ChartDataOptions,
  type ChartDataPatch,
  type CoordinateAxis,
  type CoordinateEdit,
} from "../../../chart-data";
import { chartTitleTextOf } from "../../../document/chart-text";
import { observeLang, t } from "../../i18n/localize";

const styles = css`
  :host {
    display: contents;
  }
  docen-dialog::part(dialog) {
    width: min(560px, 92vw);
  }
  .body {
    padding: 8px 4px 4px;
    display: flex;
    flex-direction: column;
    gap: 10px;
    font-size: 13px;
  }
  .row {
    display: flex;
    align-items: center;
    gap: 8px;
  }
  .row > label {
    min-width: 92px;
  }
  .row fluent-text-input {
    flex: 1;
    min-width: 0;
  }
  .grid {
    display: grid;
    gap: 4px 6px;
    align-items: center;
    overflow: auto;
    max-height: 320px;
    padding: 2px;
  }
  .grid .head {
    font-weight: 600;
  }
  .grid fluent-text-input {
    min-width: 0;
  }
  /* The row/column tool cells — small square stealth buttons. */
  .grid fluent-button.tool {
    min-width: 24px;
    padding: 0 2px;
    font-size: 12px;
    line-height: 1;
  }
  .grid .add-category {
    grid-column: 1 / -1;
    justify-self: start;
    margin-top: 2px;
  }
  .coordinates {
    overflow: auto;
    max-height: 320px;
  }
  .coordinates table {
    width: 100%;
    margin-bottom: 6px;
  }
  .coordinates input {
    width: 100%;
    box-sizing: border-box;
    font: inherit;
    padding: 4px;
  }
`;

type FluentTextInput = HTMLElement & { value: string };
type FluentButton = HTMLElement & { textContent: string };
type ChartDataSeries = NonNullable<ChartDataOptions["series"]>[number];
type ValueSeries = Extract<ChartDataSeries, { values: unknown }>;

function isValueSeries(series: ChartDataSeries): series is ValueSeries {
  return "values" in series;
}

/** The grid edits plain labels — a cached rich category/series point
 *  degrades to its text. */
const labelTextOf = (value: string | CategoryPointOptions): string =>
  typeof value === "string" ? value : value.text;

/** Accept a complete decimal literal only — unlike parseFloat, this rejects
 *  trailing text, hexadecimal notation, and non-finite values. */
const decimalNumberValueOf = (text: string): number | null => {
  if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(text)) return null;
  const parsed = Number(text);
  return Number.isFinite(parsed) ? parsed : null;
};

/** The grid edits numbers — cached string/point values parse like the
 *  inputs do (#collect); blank source cells remain null so an edit does not
 *  invent a zero data point. */
const numberValueOf = (value: ChartValue): number | null => {
  if (typeof value === "number") return Number.isFinite(value) ? value : null;
  if (typeof value === "string") return decimalNumberValueOf(value);
  if (value === null) return null;
  return typeof value.value === "number"
    ? Number.isFinite(value.value)
      ? value.value
      : null
    : decimalNumberValueOf(value.value);
};

const template = html<DocenChartDataDialog>`
  <docen-dialog ${ref("dialogEl")}>
    <div class="body">
      <div class="row">
        <label ${ref("titleLabel")}></label>
        <fluent-text-input ${ref("titleInput")}></fluent-text-input>
      </div>
      <div class="grid" ${ref("grid")}></div>
      <div class="coordinates" ${ref("coordinates")}></div>
    </div>
    <div slot="action">
      <fluent-button ${ref("cancelBtn")} @click="${(x) => x.hide()}"></fluent-button>
      <fluent-button
        appearance="accent"
        ${ref("okBtn")}
        @click="${(x) => x.applyGrid()}"
      ></fluent-button>
    </div>
  </docen-dialog>
`;

/**
 * `<docen-chart-data-dialog>` — the chart data grid (Chart Design → Edit
 * Data; Word embeds a worksheet, the flat model edits a title + a live
 * category-row × series-column grid: values and labels in text inputs,
 * with per-column ✕ / a trailing ＋ for the series and per-row ✕ / a
 * trailing "Add category" button for the categories). Opened with
 * `show(chart)` prefilled from the chart payload; commits via `chart:ok`
 * `{ patch: ChartDataPatch }` or cancels.
 */
@customElement({ name: "docen-chart-data-dialog", template, styles })
class DocenChartDataDialog extends FASTElement {
  @observable dialogEl?: HTMLElement & { heading?: string; show(): void; hide(): void };
  @observable titleLabel?: HTMLElement;
  @observable titleInput?: FluentTextInput;
  @observable grid?: HTMLElement;
  @observable coordinates?: HTMLElement;
  @observable okBtn?: HTMLElement;
  @observable cancelBtn?: HTMLElement;

  #unobserveLang?: () => void;
  #initialTitle = "";
  #initialCategoryInputs?: Map<FluentTextInput, string>;
  #coordinateColumns: {
    sourceIndex: number;
    axis: CoordinateAxis;
    inputs: Map<number, HTMLInputElement>;
  }[] = [];

  connectedCallback(): void {
    super.connectedCallback();
    this.#applyLabels();
    this.#unobserveLang = observeLang(() => this.#applyLabels());
  }

  disconnectedCallback(): void {
    this.#unobserveLang?.();
    this.#unobserveLang = undefined;
    super.disconnectedCallback();
  }

  /** Prefill from the chart payload — the series carry the columns, the
   *  categories (or the first series' value count for the category-less
   *  scatter layout) the rows. */
  show(chart: ChartDataOptions | null): void {
    const categories = chart?.categories ?? [];
    const series = chart?.series ?? [];
    const valueSeries = series.flatMap((series, sourceIndex) =>
      isValueSeries(series) ? [{ sourceIndex, series }] : [],
    );
    const categorySlotCount = Math.max(
      0,
      ...categories.map((category, index) =>
        typeof category === "string" ? index + 1 : category.index + 1,
      ),
      ...valueSeries.map(({ series }) =>
        Math.max(
          series.values.length,
          typeof series.categoryPointCount === "number" ? series.categoryPointCount : 0,
        ),
      ),
    );
    const sourceCategoriesBySlot = new Map(
      categories.map((category, index) => [
        typeof category === "string" ? index : category.index,
        category,
      ]),
    );
    // A rich title keeps its layout/style through the command; the grid edits
    // only the flattened visible text.
    this.#initialTitle = chart?.title ? chartTitleTextOf(chart.title) : "";
    if (this.titleInput) this.titleInput.value = this.#initialTitle;
    this.#sourceCategories = Array.from(
      { length: categorySlotCount },
      (_, slot) => sourceCategoriesBySlot.get(slot) ?? null,
    );
    this.#categories = this.#sourceCategories.map((category) =>
      category === null ? null : labelTextOf(category),
    );
    this.#sourceValues = valueSeries.map(({ series }) => [...series.values]);
    this.#sourceRows = Array.from({ length: categorySlotCount }, (_, slot) => slot);
    this.#series = series.flatMap((series, sourceIndex) =>
      isValueSeries(series)
        ? [
            {
              sourceIndex,
              name: labelTextOf(series.name ?? ""),
              values: series.values.map(numberValueOf),
            },
          ]
        : [],
    );
    this.#render();
    this.#renderCoordinates(series);
    if (this.grid) {
      const hasCoordinates = this.#coordinateColumns.length > 0;
      this.grid.style.display = hasCoordinates && !valueSeries.length ? "none" : "grid";
      this.#initialCategoryInputs = hasCoordinates
        ? new Map(
            Array.from(
              this.grid.querySelectorAll<FluentTextInput>("fluent-text-input"),
              (input) => [input, input.value],
            ),
          )
        : undefined;
    }
    this.dialogEl?.show();
  }

  hide(): void {
    this.dialogEl?.hide();
  }

  applyGrid(): void {
    const patch: ChartDataPatch = {};
    const edits: CoordinateEdit[] = [];
    for (const { sourceIndex, axis, inputs } of this.#coordinateColumns) {
      const points: CoordinateEdit["points"] = [];
      for (const [index, input] of inputs.entries()) {
        if (input.value === input.defaultValue) continue;
        const raw = input.value.trim();
        const value = decimalNumberValueOf(raw);
        if (raw && value === null) {
          input.setCustomValidity(t("chart-data.invalid-number", this));
          input.reportValidity();
          input.focus();
          return;
        }
        points.push({ index, value });
      }
      if (points.length) edits.push({ sourceIndex, axis, points });
    }
    if (edits.length) patch.coordinates = edits;
    if (this.titleInput && this.titleInput.value !== this.#initialTitle)
      patch.title = this.titleInput.value.trim();
    const initial = this.#initialCategoryInputs;
    const current = this.grid?.querySelectorAll<FluentTextInput>("fluent-text-input");
    if (
      !initial ||
      (current &&
        (current.length !== initial.size ||
          Array.from(current).some((input) => initial.get(input) !== input.value)))
    ) {
      Object.assign(patch, this.#categoryPatch());
    }
    this.$emit("chart:ok", { patch });
    this.hide();
  }

  #categoryPatch(): ChartDataPatch {
    this.#collect();
    return {
      categories: this.#categories.map((c) => (c === null ? null : c.trim())),
      categorySourceIndices: [...this.#sourceRows],
      series: this.#series.map((s, i) => ({
        sourceIndex: s.sourceIndex,
        name: s.name.trim() || `Series ${i + 1}`,
        values: [...(this.#sourceValues[i] ?? s.values)],
      })),
    };
  }

  #renderCoordinates(series: readonly ChartDataSeries[]): void {
    const container = this.coordinates;
    if (!container) return;
    container.replaceChildren();
    this.#coordinateColumns = [];
    series.forEach((entry, sourceIndex) => {
      if (!("xValues" in entry)) return;
      const table = document.createElement("table");
      const name =
        labelTextOf(entry.name ?? "") || `${t("chart-data.series", this)} ${sourceIndex + 1}`;
      table.createCaption().textContent = name;
      const header = table.createTHead().insertRow();
      const body = table.createTBody();
      const axes: CoordinateAxis[] = ["xValues", "yValues"];
      if ("bubbleSize" in entry) axes.push("bubbleSize");
      const occupied = new Set<number>();
      let lastIndex = 0;
      const columns = axes.map((axis) => {
        const label =
          axis === "xValues" ? "X" : axis === "yValues" ? "Y" : t("chart-data.bubble-size", this);
        const heading = document.createElement("th");
        heading.scope = "col";
        heading.textContent = label;
        header.append(heading);
        const values =
          axis === "bubbleSize" ? ("bubbleSize" in entry ? entry.bubbleSize : []) : entry[axis];
        const positions = coordinatePositions(values);
        for (const index of positions.keys()) occupied.add(index);
        lastIndex = Math.max(lastIndex, values.length - 1);
        const inputs = new Map<number, HTMLInputElement>();
        this.#coordinateColumns.push({ sourceIndex, axis, inputs });
        return { label, values, positions, inputs };
      });
      for (const count of [
        entry.xPointCount,
        entry.yPointCount,
        "bubbleSizePointCount" in entry && entry.bubbleSizePointCount,
      ]) {
        if (typeof count === "number") lastIndex = Math.max(lastIndex, count - 1);
      }
      for (const index of occupied) lastIndex = Math.max(lastIndex, index);
      occupied.add(lastIndex);
      const slots: number[] = [];
      for (const slot of [...occupied].sort((left, right) => left - right)) {
        const firstEmpty = (slots.at(-1) ?? -1) + 1;
        if (slot - firstEmpty <= MAX_COORDINATE_GAP) {
          for (let index = firstEmpty; index < slot; index++) slots.push(index);
        }
        slots.push(slot);
      }
      const collapsed = slots.length < lastIndex + 1;
      if (collapsed) header.prepend(document.createElement("th"));
      const addRow = (index: number) => {
        const row = body.insertRow();
        if (collapsed) {
          const heading = document.createElement("th");
          heading.scope = "row";
          heading.textContent = String(index + 1);
          row.append(heading);
        }
        for (const { label, values, positions, inputs } of columns) {
          const position = positions.get(index);
          const value = position === undefined ? null : values[position];
          const input = document.createElement("input");
          input.defaultValue =
            value == null ? "" : String(typeof value === "object" ? value.value : value);
          input.setAttribute("aria-label", `${name} · ${label} · ${index + 1}`);
          input.addEventListener("input", () => input.setCustomValidity(""));
          row.insertCell().append(input);
          inputs.set(index, input);
        }
      };
      for (const slot of slots) addRow(slot);
      const addLabel = t("chart-data.add-point", this);
      container.append(
        table,
        this.#toolButton(addLabel, addLabel, () => addRow(++lastIndex)),
      );
    });
    container.hidden = !this.#coordinateColumns.length;
  }

  /** The live grid state — mutated through #collect (before a structural
   *  change) so the user's unsaved edits survive every re-render. */
  #categories: (string | null)[] = [];
  #sourceCategories: (string | CategoryPointOptions | null)[] = [];
  #sourceRows: (number | null)[] = [];
  #sourceValues: ChartValue[][] = [];
  #series: { sourceIndex?: number; name: string; values: (number | null)[] }[] = [];

  /** Read the inputs back into the live state. DOM order: the header name
   *  inputs first, then row-major data rows (one category followed by its
   *  series values). */
  #collect(): void {
    const grid = this.grid;
    if (!grid) return;
    const inputs = [...grid.querySelectorAll("fluent-text-input")] as FluentTextInput[];
    const count = this.#series.length;
    this.#series = this.#series.map((s, i) => ({ ...s, name: inputs[i]?.value ?? s.name }));
    const perRow = count + 1;
    const rows = Math.floor((inputs.length - count) / perRow);
    const categories: (string | null)[] = [];
    for (let r = 0; r < rows; r++) {
      const at = count + r * perRow;
      const sourceCategory = this.#sourceCategories[r];
      const raw = inputs[at]!.value;
      const category = raw === "" && sourceCategory === null ? null : raw;
      this.#sourceCategories[r] =
        sourceCategory !== null &&
        sourceCategory !== undefined &&
        labelTextOf(sourceCategory) === category
          ? sourceCategory
          : category;
      categories.push(category);
      for (let s = 0; s < count; s++) {
        const raw = inputs[at + 1 + s]?.value.trim() ?? "";
        const value = decimalNumberValueOf(raw);
        const source = this.#sourceValues[s]?.[r];
        this.#sourceValues[s]![r] =
          source !== undefined && numberValueOf(source) === value ? source : value;
        this.#series[s]!.values[r] = value;
      }
    }
    this.#categories = categories;
  }

  #addCategory(): void {
    this.#collect();
    this.#categories.push("");
    this.#sourceRows.push(null);
    for (const s of this.#series) s.values.push(null);
    this.#sourceCategories.push("");
    for (const values of this.#sourceValues) values.push(null);
    this.#render();
  }

  #deleteCategory(row: number): void {
    if (this.#categories.length <= 1) return;
    this.#collect();
    this.#categories.splice(row, 1);
    this.#sourceRows.splice(row, 1);
    this.#sourceCategories.splice(row, 1);
    for (const s of this.#series) s.values.splice(row, 1);
    for (const values of this.#sourceValues) values.splice(row, 1);
    this.#render();
  }

  #addSeries(): void {
    this.#collect();
    this.#series.push({ name: "", values: this.#categories.map(() => null) });
    this.#sourceValues.push(this.#categories.map(() => null));
    this.#render();
  }

  #deleteSeries(index: number): void {
    if (this.#series.length <= 1) return;
    this.#collect();
    this.#series.splice(index, 1);
    this.#sourceValues.splice(index, 1);
    this.#render();
  }

  #toolButton(label: string, title: string, onClick: () => void): FluentButton {
    const btn = document.createElement("fluent-button") as FluentButton;
    btn.classList.add("tool");
    btn.textContent = label;
    btn.setAttribute("title", title);
    btn.addEventListener("click", onClick);
    return btn;
  }

  #render(): void {
    const grid = this.grid;
    if (!grid) return;
    const count = this.#series.length;
    grid.style.gridTemplateColumns = `80px repeat(${count}, minmax(64px, 1fr)) 28px`;
    const cells: HTMLElement[] = [];
    // Column tool row — one ✕ per series, then ＋ to append one.
    cells.push(document.createElement("span"));
    for (let s = 0; s < count; s++) {
      cells.push(
        this.#toolButton("✕", t("chart-data.delete-series", this), () => this.#deleteSeries(s)),
      );
    }
    cells.push(this.#toolButton("＋", t("chart-data.add-series", this), () => this.#addSeries()));
    // Header row — the empty corner, then one name cell per series.
    const corner = document.createElement("span");
    corner.className = "head";
    cells.push(corner);
    for (let s = 0; s < count; s++) {
      const input = document.createElement("fluent-text-input") as FluentTextInput;
      input.classList.add("head");
      input.value = this.#series[s]!.name;
      cells.push(input);
    }
    cells.push(document.createElement("span"));
    // One row per category (an empty label stands in for the category-less
    // scatter layout, whose rows exist only as value slots).
    const rowCount = Math.max(
      0,
      this.#categories.length,
      ...this.#series.map((s) => s.values.length),
    );
    for (let r = 0; r < rowCount; r++) {
      const cat = document.createElement("fluent-text-input") as FluentTextInput;
      cat.value = this.#categories[r] ?? "";
      cells.push(cat);
      for (let s = 0; s < count; s++) {
        const v = this.#series[s]!.values[r];
        const input = document.createElement("fluent-text-input") as FluentTextInput;
        input.value = v == null ? "" : String(v);
        cells.push(input);
      }
      cells.push(
        this.#toolButton("✕", t("chart-data.delete-category", this), () => this.#deleteCategory(r)),
      );
    }
    const addCategory = document.createElement("fluent-button") as FluentButton;
    addCategory.classList.add("add-category");
    addCategory.textContent = t("chart-data.add-category", this);
    addCategory.addEventListener("click", () => this.#addCategory());
    cells.push(addCategory);
    grid.replaceChildren(...cells);
  }

  #applyLabels(): void {
    if (this.dialogEl) this.dialogEl.heading = t("chart-data.title", this);
    if (this.titleLabel) this.titleLabel.textContent = t("chart-data.chart-title", this);
    if (this.okBtn) this.okBtn.textContent = t("options.ok", this);
    if (this.cancelBtn) this.cancelBtn.textContent = t("options.cancel", this);
  }
}

export default DocenChartDataDialog;
