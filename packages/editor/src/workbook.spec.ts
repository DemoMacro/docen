import { parseWorkbook } from "@office-open/xlsx";
// @vitest-environment happy-dom
import { describe, expect, it } from "vitest";

import DocenWorkbook from "./workbook";

describe("DocenWorkbook", () => {
  it("keeps the sparse workbook model unchanged while painting blank cells", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "value" }] }] }],
    });

    expect(editor.getContent()).toEqual({
      worksheets: [{ name: "Sheet1", rows: [{ cells: [{ reference: "A1", value: "value" }] }] }],
    });
    editor.remove();
  });

  it("round-trips values and formulas through office-open", async () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                { reference: "A1", value: 2 },
                { reference: "B1", value: 3 },
              ],
            },
            { cells: [{ reference: "A2", formula: "SUM(A1:B1)", value: 5 }] },
          ],
        },
      ],
    });

    const parsed = await parseWorkbook(await editor.saveXLSX());
    expect(parsed.worksheets?.[0]?.rows?.[0]?.cells?.map((cell) => cell.value)).toEqual([2, 3]);
    expect(parsed.worksheets?.[0]?.rows?.[1]?.cells?.[0]).toMatchObject({
      formula: { formula: "SUM(A1:B1)" },
      value: 5,
    });
    editor.remove();
  });

  it("preserves unrelated cell fields while editing a value", () => {
    const editor = new DocenWorkbook();
    const changes: Event[] = [];
    editor.addEventListener("docen:change", (event) => changes.push(event));
    document.body.append(editor);
    editor.setContent({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              cells: [
                {
                  reference: "A1",
                  value: "before",
                  style: 3,
                  graphics: [{ type: "object", href: "https://example.com" }],
                },
              ],
            },
          ],
        },
      ],
    });

    const formula = editor.shadowRoot?.querySelector<HTMLInputElement>('[data-role="formula"]');
    expect(formula).toBeTruthy();
    formula!.value = "after";
    formula!.dispatchEvent(new Event("change", { bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells?.[0]).toMatchObject({
      reference: "A1",
      value: "after",
      style: 3,
      graphics: [{ type: "hyperlink", target: "https://example.com" }],
    });
    expect(changes).toHaveLength(1);
    editor.remove();
  });

  it("returns an isolated content snapshot", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1" }] });

    const snapshot = editor.getContent();
    snapshot!.worksheets![0]!.name = "Changed outside editor";

    expect(editor.getContent()?.worksheets?.[0]?.name).toBe("Sheet1");
    editor.remove();
  });

  it("does not add an empty cell when editing is cancelled", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({ worksheets: [{ name: "Sheet1", rows: [{ cells: [] }] }] });

    const canvas = editor.shadowRoot?.querySelector<HTMLElement>('[data-role="canvas"]');
    canvas?.dispatchEvent(new KeyboardEvent("keydown", { key: "F2", bubbles: true }));
    const input = editor.shadowRoot?.querySelector<HTMLInputElement>(".editor");
    input?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));

    expect(editor.getContent()?.worksheets?.[0]?.rows?.[0]?.cells).toEqual([]);
    editor.remove();
  });

  it("keeps worksheet tabs in workbook order", () => {
    const editor = new DocenWorkbook();
    document.body.append(editor);
    editor.setContent({
      worksheets: [{ name: "First" }, { name: "Second" }, { name: "Third" }],
    });

    const tabs = [...(editor.shadowRoot?.querySelectorAll<HTMLElement>("[data-sheet]") ?? [])];
    expect(tabs.map((tab) => tab.textContent)).toEqual(["First", "Second", "Third"]);
    editor.remove();
  });
});
