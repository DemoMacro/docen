import { generateDocumentSync, type BorderOptions } from "@office-open/docx";
import { describe, it, expect } from "vitest";

import { compileDocument, parseDOCXSync } from "../converters/docx";
import { parseDocx, renderDocx } from "./table";

// float round-trips byte-faithful through the table's renderDocx/parseDocx
// attrs passthrough (SKIP_KEYS drops only rows/columnWidthsRevision) — this is
// what lets a floating table keep its anchor across DOCX→JSON→DOCX even when
// the v1 renderer degrades (absolute anchor, center) and emits no CSS.
describe("table float round-trip", () => {
  it("preserves a full float anchor verbatim", () => {
    const float = {
      horizontalAnchor: "text",
      verticalAnchor: "text",
      absoluteHorizontalPosition: 720,
      absoluteVerticalPosition: 360,
      relativeHorizontalPosition: "right",
      relativeVerticalPosition: "top",
      leftFromText: 180,
      rightFromText: 180,
      topFromText: 200,
      bottomFromText: 200,
      overlap: "neverOverlap",
    };
    const back = parseDocx({ rows: [], ...renderDocx({ type: "table", attrs: { float } }) });
    expect(back.float).toEqual(float);
  });
});

// A table's own w:tblBorders override its table style per edge (Word's
// direct-over-style rule), none/nil included.
describe("table style borders", () => {
  const single = { style: "single", size: 4, color: "000000" } as const;
  const none = { style: "none", size: 0, color: "auto" } as const;
  const grid = {
    top: single,
    bottom: single,
    left: single,
    right: single,
    insideHorizontal: single,
    insideVertical: single,
  };

  function firstCellBorders(borders?: Record<string, BorderOptions>) {
    const bytes = generateDocumentSync({
      styles: { tableStyles: [{ id: "TableGrid", name: "Table Grid", table: { borders: grid } }] },
      sections: [
        {
          children: [
            {
              table: {
                style: "TableGrid",
                ...(borders ? { borders } : {}),
                rows: [0, 1].map(() => ({
                  cells: [0, 1].map(() => ({ children: [{ paragraph: { text: "x" } }] })),
                })),
              },
            },
          ],
        },
      ],
    });
    const json = parseDOCXSync(new Uint8Array(bytes as Buffer));
    const table = compileDocument(json).sections[0]?.children[0] as {
      table: { rows: { cells: { borders?: Record<string, BorderOptions> }[] }[] };
    };
    return table.table.rows[0]?.cells[0]?.borders;
  }

  it("draws the style's inside lines when the table declares no borders", () => {
    expect(firstCellBorders()).toMatchObject({ bottom: single, right: single });
  });

  it("keeps a table whose own borders are all none borderless", () => {
    const allNone = Object.fromEntries(Object.keys(grid).map((edge) => [edge, none]));
    expect(firstCellBorders(allNone)).toBeUndefined();
  });

  it("takes the edges a table omits from its style", () => {
    expect(firstCellBorders({ top: none, bottom: none })).toMatchObject({
      bottom: single,
      right: single,
    });
  });
});
