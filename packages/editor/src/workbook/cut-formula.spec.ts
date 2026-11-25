// @vitest-environment happy-dom
import type { CellOptions, WorkbookOptions } from "@office-open/xlsx";
import { afterAll, describe, expect, it, vi } from "vitest";

import DocenWorkbook from "../workbook";

function populatedCells(editor: DocenWorkbook) {
  const cells: Record<string, { value: CellOptions["value"]; formula?: string }> = {};
  for (const sheet of editor.getContent()!.worksheets!) {
    for (const row of sheet.rows ?? []) {
      for (const cell of row.cells ?? []) {
        if (cell.value === undefined && cell.formula === undefined) continue;
        const formula = typeof cell.formula === "string" ? cell.formula : cell.formula?.formula;
        cells[`${sheet.name}!${cell.reference}`] = {
          value: cell.value,
          ...(formula !== undefined ? { formula } : {}),
        };
      }
    }
  }
  return cells;
}

async function verifyMove(options: {
  source: string;
  destination: string;
  cells: CellOptions[];
  targetCells?: CellOptions[];
  names?: NonNullable<WorkbookOptions["definedNames"]>;
  expectedNames?: string[];
  expected: ReturnType<typeof populatedCells>;
}) {
  const editor = new DocenWorkbook();
  document.body.append(editor);
  try {
    editor.setContent({
      definedNames: options.names,
      worksheets: [
        { name: "Source Data", rows: [{ cells: options.cells }] },
        ...(options.targetCells
          ? [{ name: "Target", rows: [{ cells: options.targetCells }] }]
          : []),
      ],
    });
    const root = editor.shadowRoot!;
    const select = (reference: string) => {
      const name = root.querySelector<HTMLInputElement>('[data-role="name"]')!;
      name.value = reference;
      name.dispatchEvent(new Event("change", { bubbles: true }));
    };
    const canvas = root.querySelector<HTMLElement>('[data-role="canvas"]')!;
    const shortcut = (key: string) =>
      canvas.dispatchEvent(new KeyboardEvent("keydown", { key, ctrlKey: true, bubbles: true }));
    const before = populatedCells(editor);
    select(options.source);
    shortcut("x");
    if (options.targetCells) root.querySelector<HTMLElement>('[data-sheet="1"]')!.click();
    select(options.destination);
    shortcut("v");
    const names = () => editor.getContent()?.definedNames?.map((name) => name.value);
    expect(names()).toEqual(options.expectedNames);
    expect.soft(populatedCells(editor), "paste").toEqual(options.expected);
    root.querySelector<HTMLElement>('[data-action="undo"]')!.click();
    expect.soft(populatedCells(editor), "undo").toEqual(before);
    expect(names()).toEqual(options.names?.map((name) => name.value));
    root.querySelector<HTMLElement>('[data-action="redo"]')!.click();
    expect.soft(populatedCells(editor), "redo").toEqual(options.expected);
    expect(names()).toEqual(options.expectedNames);
    await editor.openXLSX(await editor.saveXLSX());
    expect(populatedCells(editor), "reopen").toEqual(options.expected);
    expect(names()).toEqual(options.expectedNames);
  } finally {
    editor.remove();
  }
}

afterAll(() => vi.dynamicImportSettled());

describe.sequential("workbook cut formula references", () => {
  it("moves workbook and sheet-scoped named references without changing their scopes", async () => {
    await verifyMove({
      source: "A1",
      destination: "C3",
      cells: [{ reference: "A1", value: 7 }],
      targetCells: [],
      names: [
        { name: "Price", value: "'Source Data'!$A$1" },
        { name: "LocalPrice", localSheetId: 0, value: "$A$1" },
        { name: "OtherPrice", localSheetId: 1, value: "$A$1" },
      ],
      expectedNames: ["Target!$C$3", "Target!$C$3", "$A$1"],
      expected: { "Target!C3": { value: 7 } },
    });
  });
  it("retargets an absolute reference in a stationary dependent", async () => {
    await verifyMove({
      source: "A1",
      destination: "B1",
      cells: [
        { reference: "A1", value: 7 },
        { reference: "C1", formula: "$A$1+1", value: 8 },
      ],
      expected: {
        "Source Data!B1": { value: 7 },
        "Source Data!C1": { formula: "$B$1+1", value: 8 },
      },
    });
  });

  it("keeps a moved formula linked to a precedent moved with it across sheets", async () => {
    await verifyMove({
      source: "A1:B1",
      destination: "D1",
      cells: [
        { reference: "A1", value: 7 },
        { reference: "B1", formula: "A1+1", value: 8 },
      ],
      targetCells: [{ reference: "A1", value: 50 }],
      expected: {
        "Target!A1": { value: 50 },
        "Target!D1": { value: 7 },
        "Target!E1": { formula: "D1+1", value: 8 },
      },
    });
  });

  it("qualifies a source-sheet precedent when only the formula moves across sheets", async () => {
    await verifyMove({
      source: "B1",
      destination: "E1",
      cells: [
        { reference: "A1", value: 7 },
        { reference: "B1", formula: "A1+1", value: 8 },
      ],
      targetCells: [{ reference: "A1", value: 50 }],
      expected: {
        "Source Data!A1": { value: 7 },
        "Target!A1": { value: 50 },
        "Target!E1": { formula: "'Source Data'!A1+1", value: 8 },
      },
    });
  });
});
