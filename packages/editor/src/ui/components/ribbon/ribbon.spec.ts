// @vitest-environment happy-dom
import { expect, it, vi } from "vitest";

import DocenRibbon from "./ribbon";
import DocenRibbonGroup from "./ribbon-group";
import DocenRibbonPanel from "./ribbon-panel";

it("collapses the current workspace ribbon and lets tabs temporarily reveal commands", async () => {
  const workspace = document.createElement("docen-workspace");
  const ribbon = new DocenRibbon();
  const grid = document.createElement("button");
  ribbon.innerHTML =
    '<fluent-tablist><docen-ribbon-tab id="home"></docen-ribbon-tab></fluent-tablist>';
  workspace.append(ribbon, grid);
  document.body.append(workspace);
  try {
    await Promise.resolve();
    const tab = ribbon.querySelector<HTMLElement>("docen-ribbon-tab")!;
    tab.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
    expect(ribbon.currentMode).toBe("tabs-only");
    tab.click();
    expect(ribbon.hasAttribute("data-expanded")).toBe(true);
    grid.click();
    expect(ribbon.hasAttribute("data-expanded")).toBe(false);
    const shortcut = () =>
      new KeyboardEvent("keydown", { key: "F1", ctrlKey: true, bubbles: true, cancelable: true });
    document.body.dispatchEvent(shortcut());
    expect(ribbon.currentMode).toBe("tabs-only");
    expect(grid.dispatchEvent(shortcut())).toBe(false);
    expect(ribbon.currentMode).toBe("always");
  } finally {
    workspace.remove();
  }
});

it("compacts trailing groups without recreating controls and restores them on resize", () => {
  const panel = new DocenRibbonPanel();
  const leading = new DocenRibbonGroup();
  const trailing = new DocenRibbonGroup();
  const control = document.createElement("button");
  trailing.append(control);
  panel.append(leading, trailing);
  let width = 320;
  vi.spyOn(leading, "expandedWidth").mockReturnValue(150);
  vi.spyOn(trailing, "expandedWidth").mockReturnValue(160);
  let resize: (() => void) | undefined;
  vi.stubGlobal(
    "ResizeObserver",
    class {
      constructor(callback: () => void) {
        resize = callback;
      }
      observe(): void {}
      disconnect(): void {}
    },
  );
  const showPopover = Object.getOwnPropertyDescriptor(HTMLElement.prototype, "showPopover");
  Object.defineProperty(HTMLElement.prototype, "showPopover", {
    configurable: true,
    value: vi.fn(),
  });
  try {
    document.body.append(panel);
    Object.defineProperty(panel, "clientWidth", { configurable: true, get: () => width });
    expect(resize).toBeDefined();
    resize?.();
    expect(panel.querySelector("[data-compact]")).toBeNull();

    width = 240;
    resize?.();
    expect(leading.hasAttribute("data-compact")).toBe(false);
    expect(trailing.hasAttribute("data-compact")).toBe(true);
    expect(trailing.shadowRoot?.querySelector("[popover]")).not.toBeNull();

    width = 320;
    resize?.();
    expect(trailing.hasAttribute("data-compact")).toBe(false);
    expect(trailing.shadowRoot?.querySelector("[popover]")).toBeNull();
    expect(trailing.firstElementChild).toBe(control);
  } finally {
    panel.remove();
    if (showPopover) Object.defineProperty(HTMLElement.prototype, "showPopover", showPopover);
    else Reflect.deleteProperty(HTMLElement.prototype, "showPopover");
    vi.unstubAllGlobals();
  }
});
