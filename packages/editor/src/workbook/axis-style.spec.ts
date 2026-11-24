// @vitest-environment happy-dom
import type { WorkbookOptions } from "@office-open/xlsx";
import { afterAll, afterEach, describe, expect, it, vi } from "vitest";

import DocenWorkbook from "../workbook";

function mount(content: WorkbookOptions) {
  const editor = new DocenWorkbook();
  document.body.append(editor);
  editor.setContent(content);
  const root = editor.shadowRoot!;
  const change = (role: string, value: string) => {
    const field = root.querySelector<HTMLInputElement>(`[data-role="${role}"]`)!;
    field.value = value;
    field.dispatchEvent(new Event("change", { bubbles: true }));
  };
  const command = (event: string) =>
    root.querySelector("docen-ribbon")!.dispatchEvent(
      new CustomEvent("command", {
        bubbles: true,
        composed: true,
        detail: { event, pressed: true },
      }),
    );
  return { editor, change, command };
}

afterEach(() => document.body.replaceChildren());
afterAll(() => vi.dynamicImportSettled());

describe.sequential("workbook axis formatting", () => {
  it.each([
    ["B1:B1048576,D1:D1048576", "column"],
    ["A2:XFD2,A4:XFD4", "row"],
  ] as const)("formats discontiguous whole axes %s together", async (selection, axis) => {
    const { editor, change, command } = mount({ worksheets: [{ name: "Data" }] });
    const before = editor.getContent();
    change("name", selection);
    command("percent-style");
    const formatted = editor.getContent();
    command("undo");
    expect(editor.getContent()).toEqual(before);
    command("redo");
    expect(editor.getContent()).toEqual(formatted);
    await editor.openXLSX(await editor.saveXLSX());
    const book = editor.getContent()!;
    const sheet = book.worksheets![0]!;
    if (axis === "column") {
      expect(sheet.columns?.map((column) => [column.min, column.max])).toEqual([
        [2, 2],
        [4, 4],
      ]);
      expect(sheet.rows ?? []).toHaveLength(0);
      for (const column of sheet.columns!) expect(book.cellXfs![column.style!]?.numFmtId).toBe(9);
    } else {
      expect(sheet.rows?.map((row) => row.rowNumber)).toEqual([2, 4]);
      expect(sheet.rows?.flatMap((row) => row.cells ?? [])).toHaveLength(0);
      for (const row of sheet.rows!) expect(book.cellXfs![Number(row.style)]?.numFmtId).toBe(9);
    }
  });

  it("applies a number format to a keyboard-selected empty column without creating rows", async () => {
    const { editor, change, command } = mount({ worksheets: [{ name: "Data" }] });
    change("name", "D7");
    editor
      .shadowRoot!.querySelector('[data-role="canvas"]')!
      .dispatchEvent(new KeyboardEvent("keydown", { key: " ", ctrlKey: true, bubbles: true }));
    command("percent-style");
    await editor.openXLSX(await editor.saveXLSX());
    const book = editor.getContent()!;
    const sheet = book.worksheets![0]!;
    expect(sheet.rows ?? []).toHaveLength(0);
    expect(sheet.columns).toMatchObject([{ min: 4, max: 4, style: expect.any(Number) }]);
    expect(book.cellXfs![sheet.columns![0]!.style!].numFmtId).toBe(9);
    change("name", "D1048576");
    change("formula", "0.5");
    expect(editor.activeSheet!.rows![0]!.cells![0]).toMatchObject({
      reference: "D1048576",
      value: 0.5,
      style: sheet.columns![0]!.style,
    });
  });

  it("splits column intervals, preserves sparse cells and inherits on entry after reopening", async () => {
    const source = { min: 1, max: 3, width: 27, customWidth: true, outlineLevel: 1, style: 1 };
    const neighbor = { min: 6, max: 7, width: 13, hidden: true };
    const { editor, change, command } = mount({
      fonts: [{}, { italic: true }],
      numFmts: [{ numFmtId: 173, formatCode: '0.00"kg"' }],
      cellXfs: [{}, { fontId: 1, numFmtId: 173 }],
      worksheets: [
        {
          name: "Data",
          columns: [source, neighbor],
          rows: [
            {
              rowNumber: 900000,
              cells: [{ reference: "B900000", value: 3, style: { alignment: { wrapText: true } } }],
            },
          ],
        },
        { name: "Other", rows: [{ cells: [{ value: 2, style: 1 }] }] },
      ],
    });
    const before = editor.getContent()!;
    change("name", "B1:B1048576");
    command("bold");
    const single = editor.getContent()!;
    const columns = single.worksheets![0]!.columns!;
    expect(columns).toEqual([
      { ...source, max: 1 },
      { ...source, min: 2, max: 2, style: expect.any(Number) },
      { ...source, min: 3 },
      neighbor,
    ]);
    expect(single.cellXfs?.slice(0, 2)).toEqual(before.cellXfs);
    expect(single.worksheets![1]).toEqual(before.worksheets![1]);
    command("undo");
    expect(editor.getContent()).toEqual(before);
    command("redo");
    expect(editor.getContent()).toEqual(single);

    change("name", "C1:E1048576");
    command("bold");
    const sheet = editor.activeSheet!;
    expect(sheet.rows).toHaveLength(1);
    expect(sheet.rows![0]!.cells).toHaveLength(1);
    expect(sheet.columns).toEqual([
      columns[0],
      columns[1],
      { ...source, min: 3, style: columns[1]!.style },
      { min: 4, max: 5, style: expect.any(Number) },
      neighbor,
    ]);
    await editor.openXLSX(await editor.saveXLSX());
    const reopened = editor.getContent()!;
    const saved = reopened.worksheets![0]!;
    const cell = saved.rows![0]!.cells![0]!;
    expect(cell).toMatchObject({ reference: "B900000", value: 3 });
    expect(typeof cell.style).toBe("number");
    const xf = reopened.cellXfs![cell.style as number]!;
    expect(xf).toMatchObject({ alignment: { wrapText: true }, numFmtId: 173 });
    expect(reopened.fonts![xf.fontId!]).toMatchObject({ italic: true, bold: true });
    change("name", "C900001");
    change("formula", "12");
    await editor.openXLSX(await editor.saveXLSX());
    const added = editor.activeSheet!.rows!.at(-1)!.cells![0]!;
    expect(added).toMatchObject({
      reference: "C900001",
      value: 12,
      style: saved.columns![2]!.style,
    });
  });

  it("formats full rows, preserves height and stores only rows needed for inheritance", async () => {
    const { editor, change, command } = mount({
      worksheets: [
        {
          name: "Data",
          rows: [
            {
              rowNumber: 4,
              height: 35,
              cells: [{ reference: "D4", value: 4, style: { numFmt: "0.00" } }],
            },
            { rowNumber: 10, cells: [{ reference: "A10", value: 10 }] },
          ],
        },
      ],
    });
    const before = editor.getContent();
    change("name", "A3:XFD4");
    command("italic");
    const rows = editor.activeSheet!.rows!;
    expect(rows.map((row) => row.rowNumber)).toEqual([3, 4, 10]);
    expect(rows.flatMap((row) => row.cells ?? [])).toHaveLength(2);
    expect(rows[1]).toMatchObject({ height: 35, customFormat: true, style: rows[0]!.style });
    command("undo");
    expect(editor.getContent()).toEqual(before);
    command("redo");
    change("name", "XFD3");
    change("formula", "42");
    command("undo");
    expect(editor.activeSheet!.rows![0]!.cells?.length ?? 0).toBe(0);
    command("redo");
    await editor.openXLSX(await editor.saveXLSX());
    const book = editor.getContent()!;
    const [first, second, untouched] = book.worksheets![0]!.rows!;
    expect(first).toMatchObject({
      rowNumber: 3,
      customFormat: true,
      cells: [{ reference: "XFD3", value: 42, style: first!.style }],
    });
    const xf = book.cellXfs![second!.cells![0]!.style as number]!;
    expect(xf.numFmtId).toBe(2);
    expect(book.fonts![xf.fontId!]).toMatchObject({ italic: true });
    expect(untouched!.style).toBeUndefined();
  });
});
