import {
  FASTElement,
  attr,
  css,
  customElement,
  html,
  observable,
  ref,
} from "@microsoft/fast-element";

import { renderIcon } from "./command-helpers";
import { ribbonLayoutStyles } from "./layout-styles";

export const COMPACT_GROUP_WIDTH = 80;
const GROUP_PADDING = 8;

const styles = css`
  ${ribbonLayoutStyles}
  :host {
    display: flex;
    flex-direction: column;
    gap: 2px;
    padding: 0 ${String(GROUP_PADDING)}px;
    position: relative;
    /* A group never shrinks below its content width — the Tables group holds
       a 72px large button and must not be compressed by its neighbors. */
    flex-shrink: 0;
    /* Fixed group height so every tab's ribbon is the same height. Without it
       a tab whose tallest group is a single large button (~88px) is shorter
       than one with a 3-row small-button grid (~109px), and the ribbon jumps
       when switching tabs. 112px fits the tallest group (Home); shorter ones
       stretch, and .rb-group-cmds { flex:1 } keeps their buttons centered. */
    min-height: 112px;
  }
  :host([data-compact]) {
    inline-size: ${String(COMPACT_GROUP_WIDTH)}px;
    box-sizing: border-box;
    justify-content: center;
  }
  .rb-group-content {
    display: flex;
    flex: 1;
    inline-size: max-content;
  }
  .rb-group-body {
    display: flex;
    flex: none;
    flex-direction: column;
    gap: 2px;
    inline-size: max-content;
  }
  .rb-group-content[popover] {
    position: fixed;
    inset: auto;
    margin: 0;
    padding: 8px;
    box-sizing: border-box;
    max-inline-size: calc(100vw - 16px);
    max-block-size: calc(100vh - 16px);
    overflow: auto;
    border: 1px solid var(--docen-color-divider, #e2e2e2);
    border-radius: 4px;
    background: var(--docen-color-bg, #fff);
    color: inherit;
    box-shadow: 0 4px 12px rgb(0 0 0 / 16%);
  }
  .rb-group-content[popover]:not(:popover-open) {
    inset-block-start: 0;
    inset-inline-start: 0;
    max-inline-size: none;
    max-block-size: none;
    padding: 0;
    border: 0;
    clip-path: inset(50%);
    visibility: hidden;
  }
  .rb-group-toggle {
    display: none;
    min-block-size: 72px;
    padding: 4px;
    font: inherit;
    color: inherit;
    overflow-wrap: anywhere;
    border: 1px solid transparent;
    border-radius: 4px;
    background: transparent;
    cursor: pointer;
  }
  :host([data-compact]) .rb-group-toggle {
    display: grid;
    align-content: center;
    justify-items: center;
    gap: 4px;
  }
  .rb-group-toggle:hover {
    background: var(--colorSubtleBackgroundHover, #f0f0f0);
  }
  /* A vertical divider on every group's inline-end edge (including the last —
     Office groups are always separated, even when trailing space follows).
     Absolutely positioned so it spans the full group height without adding
     layout width. */
  [part="divider"] {
    position: absolute;
    inset-block: 0;
    inset-inline-end: 0;
    height: 100%;
    min-height: 0;
  }
  .rb-group-cmds {
    display: flex;
    flex-flow: row wrap;
    align-items: center;
    gap: 6px;
    flex: 1;
  }
  .rb-group-label {
    display: flex;
    align-items: center;
    gap: 4px;
    font-size: var(--docen-font-size-group-label, 10px);
    color: var(--docen-color-text-muted, #666);
    padding-top: 3px;
  }
  .rb-group-label-text {
    flex: 1;
    text-align: center;
  }
  .rb-launcher[hidden] {
    display: none;
  }
  /* Office dialog launcher: a small ⋯ at the group's inline-end. Fluent's
     :host([icon-only]) clamps the button to 32px; raise specificity past it. */
  :host([launcher]) .rb-launcher {
    flex: 0 0 auto;
    min-width: 22px;
    max-width: 22px;
    min-height: 22px;
    height: 22px;
    padding: 0;
  }
  /* Office dialog-box launcher: a small diagonal arrow (↘) at the group's
     inline-end. The icon is arrow_bidirectional_up_down tilted -45°. */
  .rb-launcher .rb-icon svg {
    display: block;
    fill: currentColor;
    width: 12px;
    height: 12px;
    transform: rotate(-45deg);
  }
`;

const template = html<DocenRibbonGroup>`
  <button
    class="rb-group-toggle"
    type="button"
    popovertarget="group-content"
    ${ref("compactTrigger")}
    @click="${(group) => group.positionPopover()}"
  >
    ${(group) => group.label}<span aria-hidden="true">▾</span>
  </button>
  <div id="group-content" class="rb-group-content" ${ref("content")}>
    <div class="rb-group-body" ${ref("body")}>
      <div class="rb-group-cmds" part="commands">
        <slot></slot>
      </div>
      <div class="rb-group-label" part="label">
        <span class="rb-group-label-text" part="label-text">${(x) => x.label}</span>
        <fluent-button
          class="rb-launcher"
          part="launcher"
          appearance="subtle"
          icon-only
          ?hidden="${(x) => !x.hasLauncher}"
          title="${(x) => x.launcher ?? ""}"
          @click="${(x) => x.onLauncherClick()}"
        >
          <span class="rb-icon" ${ref("launcherIcon")}></span>
        </fluent-button>
      </div>
    </div>
  </div>
  <fluent-divider
    part="divider"
    orientation="vertical"
    role="separator"
    aria-orientation="vertical"
  ></fluent-divider>
`;

/**
 * `<docen-ribbon-group label="Clipboard" launcher="open-font-dialog">…</docen-ribbon-group>`
 * — a labeled command cluster inside a panel, visually separated by a right
 * hairline. The default slot holds command elements. A `launcher` attribute
 * (an event name) renders an Office-style **dialog box launcher** (⋯) at the
 * label row's inline-end; clicking it emits `command` with `{ event: launcher }`.
 * Layout only (no command styling beyond the launcher).
 */
@customElement({ name: "docen-ribbon-group", template, styles })
class DocenRibbonGroup extends FASTElement {
  @attr label?: string;
  @attr launcher?: string;

  @observable launcherIcon?: HTMLSpanElement;
  @observable compactTrigger?: HTMLButtonElement;
  @observable content?: HTMLDivElement;
  @observable body?: HTMLDivElement;

  get hasLauncher(): boolean {
    return Boolean(this.launcher);
  }

  connectedCallback(): void {
    super.connectedCallback();
    if (this.launcherIcon) renderIcon(this.launcherIcon, "launcher");
  }

  expandedWidth(): number {
    return Math.ceil(this.body?.getBoundingClientRect().width ?? 0) + GROUP_PADDING * 2;
  }

  setCompact(compact: boolean): void {
    const content = this.content;
    if (!content) return;
    if (compact === this.hasAttribute("data-compact")) {
      if (compact && content.matches(":popover-open")) this.positionPopover();
      return;
    }
    const hadFocus = this.matches(":focus-within");
    this.toggleAttribute("data-compact", compact);
    if (compact) {
      content.setAttribute("popover", "auto");
      if (hadFocus) this.compactTrigger?.focus();
    } else {
      content.removeAttribute("popover");
    }
  }

  closePopover(): void {
    if (this.content?.matches(":popover-open")) this.content.hidePopover();
  }

  positionPopover(): boolean {
    const content = this.content;
    const trigger = this.compactTrigger;
    const body = this.body;
    const view = this.ownerDocument.defaultView;
    if (content && trigger && body && view) {
      const anchor = trigger.getBoundingClientRect();
      const width = Math.min(body.offsetWidth + 18, view.innerWidth - 16);
      const height = Math.min(body.offsetHeight + 18, view.innerHeight - 16);
      const preferredLeft =
        view.getComputedStyle(trigger).direction === "rtl" ? anchor.right - width : anchor.left;
      content.style.left = `${Math.max(8, Math.min(preferredLeft, view.innerWidth - width - 8))}px`;
      content.style.top = `${Math.max(8, Math.min(anchor.bottom, view.innerHeight - height - 8))}px`;
    }
    return true;
  }

  onLauncherClick(): void {
    if (!this.launcher) return;
    this.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event: this.launcher, source: this },
      }),
    );
  }
}

export default DocenRibbonGroup;
