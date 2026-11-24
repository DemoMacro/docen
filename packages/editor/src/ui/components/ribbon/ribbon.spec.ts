// @vitest-environment happy-dom
import { expect, it } from "vitest";

import DocenRibbon from "./ribbon";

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
