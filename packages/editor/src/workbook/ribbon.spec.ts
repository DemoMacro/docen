// @vitest-environment happy-dom
import { expect, it, vi } from "vitest";

import "../ui/components/ribbon/ribbon-split-button";
import { notifyLocaleChange } from "../ui/i18n";
import DocenWorkbook from "../workbook";

it("merges from the Home ribbon primary button and unmerges from its menu", async () => {
  const editor = new DocenWorkbook();
  document.body.append(editor);
  try {
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    name.value = "A1:B2";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    notifyLocaleChange();

    const control = root.querySelector('docen-ribbon-panel[value="home"] [event="merge-cells"]');
    const primary = control?.shadowRoot?.querySelector<HTMLElement>('[slot="primary-action"]');
    expect(primary).toBeTruthy();
    primary!.click();
    expect(editor.getContent()?.worksheets?.[0]?.mergeCells).toEqual([{ ref: "A1:B2" }]);
    expect(editor.activeSheet?.rows?.[0]?.cells?.[0]?.style).toMatchObject({
      alignment: { horizontal: "center" },
    });

    const unmerge = Array.from(control!.shadowRoot!.querySelectorAll("fluent-menu-item")).find(
      (item) => item.textContent === "Unmerge cells",
    );
    expect(unmerge).toBeDefined();
    unmerge!.dispatchEvent(new Event("change", { bubbles: true }));
    expect(editor.getContent()?.worksheets?.[0]?.mergeCells).toBeUndefined();
  } finally {
    editor.remove();
    await vi.dynamicImportSettled();
  }
});
