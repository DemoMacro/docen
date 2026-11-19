import { describe, expect, it } from "vitest";

import {
  worksheetBackgroundSourceOf,
  worksheetDrawingBoxOf,
  worksheetPictureSourceOf,
  worksheetSmartArtMemberOf,
} from "./drawings";

const metrics = {
  columnX: (column: number) => 42 + (column - 1) * 64,
  columnWidth: () => 64,
  rowY: (row: number) => 20 + (row - 1) * 20,
  rowHeight: () => 20,
};

describe("worksheet drawings", () => {
  it("maps a two-cell picture anchor to the worksheet grid", () => {
    expect(
      worksheetDrawingBoxOf(
        {
          col: 1,
          row: 2,
          colOffset: 91440,
          rowOffset: 45720,
          toCol: 4,
          toRow: 6,
          toColOffset: 182880,
          toRowOffset: 91440,
        },
        metrics,
      ),
    ).toEqual({ x: 51.6, y: 44.8, width: 201.6, height: 84.8 });
  });

  it("uses absolute anchors and extents", () => {
    expect(
      worksheetDrawingBoxOf(
        {
          anchorType: "absolute",
          absoluteX: 914400,
          absoluteY: 457200,
          extentCx: 1828800,
          extentCy: 914400,
          col: 0,
          row: 0,
        },
        metrics,
      ),
    ).toEqual({ x: 96, y: 48, width: 192, height: 96 });
  });

  it("adds the editor headers to absolute worksheet coordinates", () => {
    expect(
      worksheetDrawingBoxOf(
        {
          anchorType: "absolute",
          absoluteX: 914400,
          absoluteY: 457200,
          extentCx: 1828800,
          extentCy: 914400,
          col: 0,
          row: 0,
        },
        { ...metrics, originX: 42, originY: 20 },
      ),
    ).toEqual({ x: 138, y: 68, width: 192, height: 96 });
  });

  it("creates browser sources for raster pictures only", () => {
    expect(
      worksheetPictureSourceOf({
        col: 0,
        row: 0,
        type: "png",
        data: new Uint8Array([0, 1, 2]),
      }),
    ).toBe("data:image/png;base64,AAEC");
    expect(worksheetPictureSourceOf({ col: 0, row: 0, type: "png", data: [0, 1, 2] })).toBe(
      "data:image/png;base64,AAEC",
    );
    expect(
      worksheetPictureSourceOf({
        col: 0,
        row: 0,
        type: "png",
        sourceUrl: "https://example.test/image.png",
      }),
    ).toBe("https://example.test/image.png");
    expect(
      worksheetPictureSourceOf({ col: 0, row: 0, type: "emf", data: new Uint8Array([0]) }),
    ).toBeUndefined();
  });

  it("creates a browser source for a worksheet background image", () => {
    expect(worksheetBackgroundSourceOf({ type: "png", data: new Uint8Array([0, 1, 2]) })).toBe(
      "data:image/png;base64,AAEC",
    );
  });

  it("projects worksheet SmartArt through the presentation projection", () => {
    const member = worksheetSmartArtMemberOf(
      {
        col: 1,
        row: 2,
        toCol: 3,
        toRow: 5,
        nodes: [{ text: "Quarterly", children: [] }],
        layout: "urn:microsoft.com/office/officeart/2005/8/layout/hProcess",
      },
      metrics,
      (projection, transform) => ({ projection, transform }),
    );

    expect(member).toMatchObject({
      projection: {
        x: 42 * 9525,
        y: 40 * 9525,
        width: 128 * 9525,
        height: 60 * 9525,
        nodes: [{ text: "Quarterly", children: [] }],
        layout: "urn:microsoft.com/office/officeart/2005/8/layout/hProcess",
      },
      transform: { sx: 1, sy: 1, dx: 0, dy: 0 },
    });
  });
});
