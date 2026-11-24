// @vitest-environment happy-dom
import { expect, it, vi } from "vitest";

import "../ui/components/ribbon/ribbon-split-button";
import { notifyLocaleChange } from "../ui/i18n";
import DocenWorkbook from "../workbook";

it("steps each selected cell's font size and rejects sizes outside Excel's increments", async () => {
  const editor = new DocenWorkbook();
  document.body.append(editor);
  try {
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", style: { font: { size: 11 } } },
                { reference: "B1", style: { font: { size: 28 } } },
              ],
            },
          ],
        },
      ],
    });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    name.value = "A1:B1";
    name.dispatchEvent(new Event("change", { bubbles: true }));
    const command = (event: string, value?: string) =>
      root
        .querySelector("docen-ribbon")!
        .dispatchEvent(
          new CustomEvent("command", { detail: { event, value }, bubbles: true, composed: true }),
        );
    command("grow-font");
    const sizes = () =>
      editor.activeSheet!.rows![0]!.cells!.map(
        (cell) => typeof cell.style === "object" && cell.style.font?.size,
      );
    expect(sizes()).toEqual([12, 36]);
    command("shrink-font");
    expect(sizes()).toEqual([11, 28]);
    command("font-size", "10.5");
    command("font-size", "10.2");
    command("font-size", "410");
    expect(sizes()).toEqual([10.5, 10.5]);
    command("undo");
    expect(sizes()).toEqual([11, 28]);
  } finally {
    editor.remove();
    await vi.dynamicImportSettled();
  }
});

it("applies an outside border only to the perimeter and repeats it from the primary button", async () => {
  const editor = new DocenWorkbook();
  document.body.append(editor);
  try {
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });
    const root = editor.shadowRoot!;
    const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
    const select = (range: string) => {
      name.value = range;
      name.dispatchEvent(new Event("change", { bubbles: true }));
    };
    select("B2:D4");
    notifyLocaleChange();
    const control = root.querySelector('[event="cell-border"]')!.shadowRoot!;
    const outside = [...control.querySelectorAll("fluent-menu-item")].find(
      (item) => item.textContent === "Outside borders",
    )!;
    outside.dispatchEvent(new Event("change", { bubbles: true }));
    select("G7");
    control.querySelector<HTMLElement>('[slot="primary-action"]')!.click();
    await editor.openXLSX(await editor.saveXLSX());
    const book = editor.getContent()!;
    const cells = book.worksheets![0]!.rows!.flatMap((row) => row.cells ?? []);
    expect(cells).toHaveLength(9);
    const sides = (reference: string) => {
      const cell = cells.find((item) => item.reference === reference)!;
      const border = book.borders![book.cellXfs![Number(cell.style)]!.borderId!]!;
      return (["top", "bottom", "left", "right"] as const).filter(
        (side) => border[side]?.style === "thin",
      );
    };
    expect(sides("B2")).toEqual(["top", "left"]);
    expect(sides("C4")).toEqual(["bottom"]);
    expect(sides("G7")).toEqual(["top", "bottom", "left", "right"]);
  } finally {
    editor.remove();
    await vi.dynamicImportSettled();
  }
});

it("edits a logical leading border in RTL and restores it with undo after clearing", async () => {
  const editor = new DocenWorkbook();
  document.body.append(editor);
  try {
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                {
                  reference: "A1",
                  value: "א",
                  styleRaw: "stale",
                  style: { alignment: { readingOrder: 2 }, border: { start: { style: "thick" } } },
                },
              ],
            },
          ],
        },
      ],
    });
    const ribbon = editor.shadowRoot!.querySelector("docen-ribbon")!;
    const command = (event: string, value?: string) =>
      ribbon.dispatchEvent(
        new CustomEvent("command", { detail: { event, value }, bubbles: true, composed: true }),
      );
    command("cell-border", "right");
    const formatted = editor.getContent();
    const cell = formatted!.worksheets![0]!.rows![0]!.cells![0]!;
    expect(cell.styleRaw).toBeUndefined();
    expect(cell.style).toMatchObject({ border: { start: { style: "thin" } } });
    command("cell-border", "none");
    expect(editor.activeSheet?.rows?.[0]?.cells?.[0]?.style).toMatchObject({
      border: { start: { style: "none" } },
    });
    command("undo");
    expect(editor.getContent()).toEqual(formatted);
    await editor.openXLSX(await editor.saveXLSX());
    const book = editor.getContent()!;
    const index = Number(book.worksheets![0]!.rows![0]!.cells![0]!.style);
    expect(book.borders![book.cellXfs![index]!.borderId!]!.start?.style).toBe("thin");
  } finally {
    editor.remove();
    await vi.dynamicImportSettled();
  }
});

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
