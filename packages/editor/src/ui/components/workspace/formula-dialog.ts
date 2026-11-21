import { FASTElement, css, customElement, html, observable, ref } from "@microsoft/fast-element";
import { formulaFunctions, type FormulaFunctionCategory } from "@office-open/formula";

import { observeLang, t } from "../../i18n/localize";

const CATEGORIES: FormulaFunctionCategory[] = [
  "cube",
  "database",
  "dateTime",
  "dynamicArray",
  "engineering",
  "financial",
  "information",
  "lambda",
  "logical",
  "lookupReference",
  "math",
  "openFormula",
  "other",
  "statistical",
  "text",
];
const RESULT_LIMIT = 50;

export function filterFormulaFunctions(
  query: string,
  category: FormulaFunctionCategory | "all",
): typeof formulaFunctions {
  const normalized = query.trim().toLocaleLowerCase();
  return formulaFunctions
    .filter(
      (entry) =>
        (category === "all" || entry.category === category) &&
        (!normalized || entry.name.toLocaleLowerCase().includes(normalized)),
    )
    .sort((left, right) => left.name.localeCompare(right.name));
}

export function formulaFunctionResults(
  query: string,
  category: FormulaFunctionCategory | "all",
  visibleCount: number,
): { entries: typeof formulaFunctions; total: number } {
  const matches = filterFormulaFunctions(query, category);
  return { entries: matches.slice(0, Math.max(RESULT_LIMIT, visibleCount)), total: matches.length };
}

const styles = css`
  :host {
    display: contents;
  }
  docen-dialog::part(dialog) {
    width: min(620px, 94vw);
  }
  .body {
    display: grid;
    grid-template-columns: 180px minmax(0, 1fr);
    gap: 12px;
    min-height: 330px;
    padding: 8px 4px 4px;
    font-size: 13px;
  }
  .filters,
  .results {
    display: flex;
    flex-direction: column;
    gap: 8px;
    min-width: 0;
  }
  .filters label {
    display: flex;
    flex-direction: column;
    gap: 4px;
  }
  input,
  select {
    box-sizing: border-box;
    width: 100%;
    min-height: 32px;
    padding: 4px 8px;
    border: 1px solid var(--colorNeutralStroke1, #bdbdbd);
    border-radius: 4px;
    background: var(--colorNeutralBackground1, #fff);
    color: inherit;
    font: inherit;
  }
  .list {
    min-height: 0;
    flex: 1 1 auto;
    overflow: auto;
    border: 1px solid var(--colorNeutralStroke2, #e0e0e0);
    border-radius: 4px;
  }
  .list button {
    display: block;
    width: 100%;
    padding: 6px 8px;
    border: 0;
    background: transparent;
    color: inherit;
    font: inherit;
    text-align: start;
    cursor: pointer;
  }
  .list button:hover,
  .list button[aria-selected="true"] {
    background: var(--colorNeutralBackground1Hover, #f5f5f5);
  }
  .list button[aria-selected="true"] {
    outline: 2px solid var(--colorBrandStroke1, #0f6cbd);
    outline-offset: -2px;
  }
  .list [aria-disabled="true"] {
    padding: 12px;
    color: var(--colorNeutralForeground3, #616161);
  }
  .more {
    align-self: flex-start;
  }
  .details {
    min-height: 74px;
    padding: 8px 10px;
    border: 1px solid var(--colorNeutralStroke2, #e0e0e0);
    border-radius: 4px;
  }
  .details strong {
    display: block;
    margin-block-end: 4px;
  }
  .details p {
    margin: 2px 0;
    color: var(--colorNeutralForeground2, #424242);
  }
  @media (max-width: 520px) {
    .body {
      grid-template-columns: minmax(0, 1fr);
      min-height: 0;
    }
    .list {
      max-height: 220px;
    }
  }
`;

const template = html<DocenFormulaDialog>`
  <docen-dialog ${ref("dialogEl")}>
    <div class="body">
      <div class="filters">
        <label>
          <span data-i18n="formulaDialog.search"></span>
          <input type="search" ${ref("searchInput")} autocomplete="off" />
        </label>
        <label>
          <span data-i18n="formulaDialog.category"></span>
          <select ${ref("categorySelect")}>
            <option value="all" data-i18n="formulaDialog.all"></option>
          </select>
        </label>
        <div class="details" ${ref("details")}></div>
      </div>
      <div class="results">
        <div class="list" role="listbox" tabindex="0" ${ref("list")}></div>
        <div data-role="count" aria-live="polite"></div>
        <fluent-button class="more" ${ref("moreBtn")}></fluent-button>
      </div>
    </div>
    <div slot="action">
      <fluent-button ${ref("cancelBtn")} @click="${(x) => x.hide()}"></fluent-button>
      <fluent-button
        appearance="accent"
        ${ref("insertBtn")}
        @click="${(x) => x.insert()}"
      ></fluent-button>
    </div>
  </docen-dialog>
`;

@customElement({ name: "docen-formula-dialog", template, styles })
class DocenFormulaDialog extends FASTElement {
  @observable dialogEl?: HTMLElement & { heading?: string; show(): void; hide(): void };
  @observable searchInput?: HTMLInputElement;
  @observable categorySelect?: HTMLSelectElement;
  @observable list?: HTMLElement;
  @observable details?: HTMLElement;
  @observable insertBtn?: HTMLElement;
  @observable cancelBtn?: HTMLElement;
  @observable moreBtn?: HTMLElement;

  #matches: typeof formulaFunctions = [];
  #selected = "";
  #visibleCount = RESULT_LIMIT;
  #unsubscribe?: () => void;

  connectedCallback(): void {
    super.connectedCallback();
    this.#renderCategories();
    this.#applyLabels();
    this.#renderResults();
    this.searchInput?.addEventListener("input", this.#onFilterChange);
    this.searchInput?.addEventListener("keydown", this.#onSearchKeyDown);
    this.categorySelect?.addEventListener("change", this.#onFilterChange);
    this.list?.addEventListener("keydown", this.#onListKeyDown);
    this.list?.addEventListener("click", this.#onListClick);
    this.moreBtn?.addEventListener("click", this.#onShowMore);
    this.#unsubscribe = observeLang(() => {
      this.#applyLabels();
      this.#renderCategories();
      this.#renderResults();
    });
  }

  disconnectedCallback(): void {
    this.searchInput?.removeEventListener("input", this.#onFilterChange);
    this.searchInput?.removeEventListener("keydown", this.#onSearchKeyDown);
    this.categorySelect?.removeEventListener("change", this.#onFilterChange);
    this.list?.removeEventListener("keydown", this.#onListKeyDown);
    this.list?.removeEventListener("click", this.#onListClick);
    this.moreBtn?.removeEventListener("click", this.#onShowMore);
    this.#unsubscribe?.();
    this.#unsubscribe = undefined;
    super.disconnectedCallback();
  }

  show(): void {
    this.#renderResults();
    this.dialogEl?.show();
    requestAnimationFrame(() => {
      this.searchInput?.focus();
      this.searchInput?.select();
    });
  }

  hide(): void {
    this.dialogEl?.hide();
  }

  insert(): void {
    if (!this.#selected) return;
    this.$emit("formula:insert", { name: this.#selected });
    this.hide();
  }

  #onFilterChange = (): void => {
    this.#visibleCount = RESULT_LIMIT;
    this.#renderResults();
  };

  #onShowMore = (): void => {
    this.#visibleCount += RESULT_LIMIT;
    this.#renderResults();
  };

  #onSearchKeyDown = (event: KeyboardEvent): void => {
    if (event.key !== "ArrowDown" || this.#matches.length === 0) return;
    event.preventDefault();
    this.list?.focus();
  };

  #onListClick = (event: Event): void => {
    const option =
      event.target instanceof Element
        ? event.target.closest<HTMLButtonElement>("button[data-name]")
        : null;
    if (!option) return;
    this.#select(option.dataset.name ?? "");
    if (event instanceof MouseEvent && event.detail > 1) this.insert();
  };

  #onListKeyDown = (event: Event): void => {
    if (!(event instanceof KeyboardEvent)) return;
    const index = this.#matches.findIndex((entry) => entry.name === this.#selected);
    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault();
      const step = event.key === "ArrowDown" ? 1 : -1;
      const next = this.#matches[Math.max(0, Math.min(this.#matches.length - 1, index + step))];
      if (next) this.#select(next.name);
    } else if (event.key === "Enter") {
      event.preventDefault();
      this.insert();
    }
  };

  #renderCategories(): void {
    if (!this.categorySelect) return;
    const selected = this.categorySelect.value || "all";
    const all = this.categorySelect.querySelector<HTMLOptionElement>('option[value="all"]');
    if (all) all.textContent = t("formulaDialog.all", this);
    this.categorySelect.replaceChildren(...(all ? [all] : []));
    for (const category of CATEGORIES) {
      const option = document.createElement("option");
      option.value = category;
      option.textContent = t(`formulaDialog.category.${category}`, this);
      this.categorySelect.append(option);
    }
    this.categorySelect.value = selected;
  }

  #renderResults(): void {
    if (!this.list) return;
    const query = this.searchInput?.value ?? "";
    const selectedCategory = this.categorySelect?.value ?? "all";
    const category = CATEGORIES.find((candidate) => candidate === selectedCategory) ?? "all";
    const page = formulaFunctionResults(query, category, this.#visibleCount);
    this.#matches = page.entries;
    if (!this.#matches.some((entry) => entry.name === this.#selected))
      this.#selected = this.#matches[0]?.name ?? "";
    const results: HTMLElement[] = this.#matches.map((entry) => {
      const button = document.createElement("button");
      button.type = "button";
      button.dataset.name = entry.name;
      button.setAttribute("role", "option");
      button.setAttribute("aria-selected", String(entry.name === this.#selected));
      button.textContent = entry.name;
      return button;
    });
    if (results.length === 0) {
      const empty = document.createElement("div");
      empty.setAttribute("aria-disabled", "true");
      empty.textContent = t("formulaDialog.noResults", this);
      results.push(empty);
    }
    this.list.replaceChildren(...results);
    const count = this.shadowRoot?.querySelector<HTMLElement>('[data-role="count"]');
    if (count)
      count.textContent = t("formulaDialog.resultCount", this)
        .replace("{shown}", String(this.#matches.length))
        .replace("{total}", String(page.total));
    if (this.moreBtn) {
      this.moreBtn.hidden = this.#matches.length >= page.total;
      this.moreBtn.textContent = t("formulaDialog.showMore", this);
    }
    this.#renderDetails();
  }

  #select(name: string): void {
    if (!this.#matches.some((entry) => entry.name === name)) return;
    this.#selected = name;
    this.list?.querySelectorAll<HTMLButtonElement>("button[data-name]").forEach((button) => {
      button.setAttribute("aria-selected", String(button.dataset.name === name));
    });
    this.#renderDetails();
  }

  #renderDetails(): void {
    if (!this.details) return;
    const entry = this.#matches.find((candidate) => candidate.name === this.#selected);
    if (!entry) {
      this.details.replaceChildren();
      return;
    }
    const title = document.createElement("strong");
    title.textContent = `=${entry.name}(…)`;
    const args = document.createElement("p");
    args.textContent = t("formulaDialog.arguments", this)
      .replace("{min}", String(entry.minArgs))
      .replace("{max}", String(entry.maxArgs));
    this.details.replaceChildren(title, args);
    if (entry.externalContext) {
      const context = document.createElement("p");
      context.textContent = t("formulaDialog.external", this);
      this.details.append(context);
    }
  }

  #applyLabels(): void {
    if (this.dialogEl) this.dialogEl.heading = t("formulaDialog.title", this);
    if (this.searchInput)
      this.searchInput.setAttribute("aria-label", t("formulaDialog.search", this));
    if (this.cancelBtn) this.cancelBtn.textContent = t("options.cancel", this);
    if (this.insertBtn) this.insertBtn.textContent = t("formulaDialog.insert", this);
    if (this.moreBtn) this.moreBtn.textContent = t("formulaDialog.showMore", this);
    this.shadowRoot?.querySelectorAll<HTMLElement>("[data-i18n]").forEach((element) => {
      element.textContent = t(element.dataset.i18n!, this);
    });
  }
}

export default DocenFormulaDialog;
