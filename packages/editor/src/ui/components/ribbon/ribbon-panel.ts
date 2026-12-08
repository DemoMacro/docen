import { FASTElement, attr, customElement, html } from "@microsoft/fast-element";

import DocenRibbonGroup, { COMPACT_GROUP_WIDTH } from "./ribbon-group";

/**
 * `<docen-ribbon-panel value="home">…</docen-ribbon-panel>` — a transparent
 * pass-through container for one tab's groups. It owns neither layout nor
 * visibility: the parent `<docen-ribbon>` flags the active panel with
 * `data-active` and styles the slotted panels via `::slotted`. Keeping this
 * element free of any `:host{display:…}` means the parent's visibility rule
 * can never be shadowed.
 */
const template = html<DocenRibbonPanel>`<slot
  @slotchange="${(panel) => panel.observeGroups()}"
></slot>`;

@customElement({ name: "docen-ribbon-panel", template })
class DocenRibbonPanel extends FASTElement {
  @attr value?: string;

  #observer?: ResizeObserver;
  #groups: DocenRibbonGroup[] = [];

  connectedCallback(): void {
    super.connectedCallback();
    if (
      typeof ResizeObserver !== "function" ||
      typeof HTMLElement.prototype.showPopover !== "function"
    )
      return;
    this.#observer = new ResizeObserver(() => this.#fitGroups());
    this.observeGroups();
  }

  disconnectedCallback(): void {
    this.#observer?.disconnect();
    this.#observer = undefined;
    this.#groups = [];
    super.disconnectedCallback();
  }

  observeGroups(): void {
    const observer = this.#observer;
    if (!observer) return;
    observer.disconnect();
    this.#groups = [...this.children].filter((child) => child instanceof DocenRibbonGroup);
    observer.observe(this);
    for (const group of this.#groups) observer.observe(group);
  }

  #fitGroups(): void {
    const available = this.clientWidth;
    if (available === 0) {
      for (const group of this.#groups) group.closePopover();
      return;
    }
    const groups = this.#groups.map((group) => ({ group, width: group.expandedWidth() }));
    let total = groups.reduce((sum, { width }) => sum + width, 0);
    for (const { group, width } of groups.reverse()) {
      const compact = total > available && width > COMPACT_GROUP_WIDTH;
      if (compact) total -= width - COMPACT_GROUP_WIDTH;
      group.setCompact(compact);
    }
  }
}

export default DocenRibbonPanel;
