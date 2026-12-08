import type { Menu } from "@fluentui/web-components";

import { appendMenuItems } from "./ribbon/command-helpers";
import type { RibbonMenuItem } from "./ribbon/ribbon-menu";

// Lazily built on first connect — a module-load grab would throw in any
// DOM-less import (node specs, SSR) instead of waiting for a real document.
let template: HTMLTemplateElement | null = null;

const menuTemplate = (): HTMLTemplateElement => {
  if (!template) {
    template = document.createElement("template");
    template.innerHTML = `
  <style>
    :host { display: flex; flex-direction: column; }
    [part="trigger"] { flex: 1; min-height: 0; display: flex; }
    fluent-menu { display: contents; }
  </style>
  <div part="trigger"><slot></slot></div>
  <fluent-menu part="menu" open-on-context style="--menu-max-height: auto;">
    <span slot="trigger" hidden></span>
    <fluent-menu-list focusgroup="menu" part="list" tabindex="-1"></fluent-menu-list>
  </fluent-menu>`;
  }
  return template;
};

/**
 * `<docen-context-menu items='[{...}]'>…editor content…</docen-context-menu>` —
 * Opens a Fluent menu at the cursor on `contextmenu`. The slotted workspace
 * handles its own keyboard input. Menu items emit `command` with `{ event, value }`.
 */
class DocenContextMenu extends HTMLElement {
  static get observedAttributes(): string[] {
    return ["items"];
  }

  attributeChangedCallback(name: string): void {
    if (name === "items") this.#renderItems();
  }

  #menu?: Menu;
  #list?: HTMLElement;
  #previousFocus?: HTMLElement;
  /** The document-level click listener that closes the menu (see #armDismiss). */
  #dismiss?: (event: Event) => void;

  disconnectedCallback(): void {
    this.removeEventListener("contextmenu", this.#onContextMenu, true);
    this.#list?.removeEventListener("keydown", this.#onMenuKeyDown);
    this.#disarmDismiss();
  }

  connectedCallback(): void {
    if (!this.shadowRoot) {
      this.attachShadow({ mode: "open" }).append(menuTemplate().content.cloneNode(true));
    }
    this.#menu = this.shadowRoot!.querySelector<Menu>("fluent-menu")!;
    this.#list = this.shadowRoot!.querySelector("fluent-menu-list")!;
    this.addEventListener("contextmenu", this.#onContextMenu, true);
    this.#list.addEventListener("keydown", this.#onMenuKeyDown);
    this.#renderItems();
  }

  #onContextMenu = (event: MouseEvent): void => {
    event.preventDefault();
    if (!this.#list || !this.#menu) return;
    if (!this.#list.matches(":popover-open")) {
      const root = this.getRootNode();
      const active =
        root instanceof ShadowRoot ? root.activeElement : this.ownerDocument.activeElement;
      this.#previousFocus = active instanceof HTMLElement ? active : undefined;
    }
    this.#list.style.top = `${event.clientY}px`;
    this.#list.style.left = `${event.clientX}px`;
    event.stopPropagation();
    this.#menu.openMenu();
    this.#armDismiss();
  };

  #onMenuKeyDown = (event: KeyboardEvent): void => {
    if (event.key !== "Escape" || event.defaultPrevented) return;
    event.preventDefault();
    this.#menu?.closeMenu();
    this.#previousFocus?.focus({ preventScroll: true });
    this.#disarmDismiss();
  };

  /** Dismiss before workspace click handlers can stop propagation. */
  #armDismiss(): void {
    if (this.#dismiss) return;
    this.#dismiss = (event) => {
      if (!this.#list || event.composedPath().includes(this.#list)) return;
      this.#disarmDismiss();
      this.#menu?.closeMenu();
    };
    this.ownerDocument.addEventListener("click", this.#dismiss, true);
  }

  #disarmDismiss(): void {
    if (this.#dismiss) this.ownerDocument.removeEventListener("click", this.#dismiss, true);
    this.#dismiss = undefined;
    this.#previousFocus = undefined;
  }

  get items(): RibbonMenuItem[] {
    try {
      return JSON.parse(this.getAttribute("items") ?? "[]") as RibbonMenuItem[];
    } catch {
      return [];
    }
  }

  #renderItems(): void {
    const list = this.shadowRoot?.querySelector<HTMLElement>("fluent-menu-list");
    if (list) appendMenuItems(list, this.items, (item) => this.#emit(item));
  }

  #emit(item: RibbonMenuItem): void {
    this.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: {
          event: item.event ?? item.value ?? item.text,
          value: item.value,
          source: this,
        },
      }),
    );
  }
}

customElements.define("docen-context-menu", DocenContextMenu);

export default DocenContextMenu;
