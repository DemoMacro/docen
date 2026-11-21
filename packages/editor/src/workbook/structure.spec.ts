import { describe, expect, it } from "vitest";

import {
  transformAddress,
  transformAddressRange,
  transformCellReference,
  transformFormulaReferences,
  transformRangeReference,
  transformWorkbookReferences,
  transformWorksheetOptions,
  type StructureChange,
} from "./structure";

describe("worksheet structure address transforms", () => {
  it("maps cell and range coordinates for inserted and deleted axes", () => {
    const insertRows: StructureChange = { axis: "row", at: 3, count: 2, operation: "insert" };
    const deleteRows: StructureChange = { axis: "row", at: 2, count: 2, operation: "delete" };

    expect(transformAddress(3, insertRows)).toBe(5);
    expect(transformAddress(3, deleteRows)).toBeUndefined();
    expect(transformAddressRange(1, 5, insertRows)).toEqual([1, 7]);
    expect(transformAddressRange(1, 5, deleteRows)).toEqual([1, 3]);
    expect(transformAddressRange(2, 3, deleteRows)).toBeUndefined();
  });

  it("rewrites cells and ranges when rows or columns are inserted", () => {
    expect(
      transformFormulaReferences(
        "=SUM(A1:A5)+B3",
        { axis: "row", at: 3, count: 2, operation: "insert" },
        "Sheet1",
        "Sheet1",
      ),
    ).toBe("=SUM(A1:A7)+B5");

    expect(
      transformFormulaReferences(
        "=SUM(B2:D8)",
        { axis: "column", at: 2, count: 1, operation: "insert" },
        "Sheet1",
        "Sheet1",
      ),
    ).toBe("=SUM(C2:E8)");
  });

  it("rewrites whole-row and whole-column references", () => {
    expect(
      transformFormulaReferences(
        "=SUM(2:5)",
        { axis: "row", at: 4, count: 2, operation: "insert" },
        "Sheet1",
        "Sheet1",
      ),
    ).toBe("=SUM(2:7)");

    expect(
      transformFormulaReferences(
        "=SUM(B:D)",
        { axis: "column", at: 3, count: 1, operation: "insert" },
        "Sheet1",
        "Sheet1",
      ),
    ).toBe("=SUM(B:E)");
  });

  it("preserves absolute cell markers in direct addresses", () => {
    const change: StructureChange = { axis: "row", at: 2, count: 1, operation: "insert" };
    expect(transformCellReference("$b$2", change)).toBe("$B$3");
    expect(transformRangeReference("$A$1:$B$4", change)).toBe("$A$1:$B$5");
  });

  it("produces #REF! for deleted cells and contracts partially deleted ranges", () => {
    expect(
      transformFormulaReferences(
        "=A3+SUM(B1:B5)",
        { axis: "row", at: 2, count: 2, operation: "delete" },
        "Sheet1",
        "Sheet1",
      ),
    ).toBe("=#REF!+SUM(B1:B3)");

    expect(
      transformFormulaReferences(
        "=SUM(A2:A3)",
        { axis: "row", at: 2, count: 2, operation: "delete" },
        "Sheet1",
        "Sheet1",
      ),
    ).toBe("=SUM(#REF!)");
  });

  it("only rewrites references to the changed worksheet", () => {
    expect(
      transformFormulaReferences(
        "=SUM(Data!A1,'Other Sheet'!B2)",
        { axis: "row", at: 1, count: 1, operation: "insert" },
        "Summary",
        "Data",
      ),
    ).toBe("=SUM(Data!A2,'Other Sheet'!B2)");
  });

  it("transforms worksheet cells, merges, filters, validations, and drawing anchors", () => {
    const sheet = {
      name: "Sheet1",
      rows: [
        { rowNumber: 1, cells: [{ reference: "A1", value: "top" }] },
        { rowNumber: 2, cells: [{ reference: "A2", value: "move" }] },
      ],
      mergeCells: [{ ref: "A1:B2" }],
      autoFilter: "A1:B2",
      dataValidations: [{ sqref: "A2:A4", type: "whole" as const }],
      images: [
        {
          col: 1,
          row: 1,
          toCol: 3,
          toRow: 4,
          anchorType: "twoCell" as const,
          rId: "rId1",
          type: "png" as const,
        },
      ],
    };
    transformWorksheetOptions(sheet, { axis: "row", at: 2, count: 1, operation: "insert" });
    expect(sheet.rows?.map((row) => row.rowNumber)).toEqual([1, 3]);
    expect(sheet.rows?.[1]?.cells?.[0]?.reference).toBe("A3");
    expect(sheet.mergeCells?.[0]?.ref).toBe("A1:B3");
    expect(sheet.autoFilter).toBe("A1:B3");
    expect(sheet.dataValidations?.[0]?.sqref).toBe("A3:A5");
    expect(sheet.images?.[0]?.row).toBe(1);
    expect(sheet.images?.[0]?.toRow).toBe(5);
  });

  it("moves table filter ranges and updates relative filter column ids", () => {
    const sheet = {
      name: "Sheet1",
      autoFilter: {
        ref: "C1:F8",
        columns: [{ colId: 0 }, { colId: 2 }, { colId: 3 }],
      },
    };
    transformWorksheetOptions(sheet, {
      axis: "column",
      at: 5,
      count: 1,
      operation: "insert",
    });
    expect(sheet.autoFilter.ref).toBe("C1:G8");
    expect(sheet.autoFilter.columns?.map((filter) => filter.colId)).toEqual([0, 3, 4]);
  });

  it("rejects page breaks and updates chart data references", () => {
    expect(() =>
      transformWorksheetOptions(
        { name: "Sheet1", rowBreaks: [{ id: 3, min: 1, max: 5 }] },
        { axis: "row", at: 2, count: 1, operation: "insert" },
      ),
    ).toThrow(/page-break ranges/iu);

    const chart = {
      col: 1,
      row: 1,
      type: "column" as const,
      series: [
        {
          name: "Revenue",
          nameFormula: "Sheet1!$A$1",
          valueFormula: "Sheet1!$B$2:$B$4",
          values: [1, 2, 3],
        },
      ],
    };
    transformWorkbookReferences(
      { worksheets: [{ name: "Sheet1", charts: [chart] }] },
      { name: "Sheet1" },
      { axis: "row", at: 2, count: 1, operation: "insert" },
    );
    expect(chart.series[0]?.nameFormula).toBe("Sheet1!$A$1");
    expect(chart.series[0]?.valueFormula).toBe("Sheet1!$B$3:$B$5");
  });

  it("rejects worksheet parts whose range semantics are not supported", () => {
    expect(() =>
      transformWorksheetOptions(
        { name: "Sheet1", pivotTables: [{} as never] },
        {
          axis: "row",
          at: 1,
          count: 1,
          operation: "insert",
        },
      ),
    ).toThrow(/cannot be changed safely/iu);
  });
});
