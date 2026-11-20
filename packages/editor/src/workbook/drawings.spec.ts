import { describe, expect, it } from "vitest";

import {
  worksheetBackgroundSourceOf,
  worksheetConnectorVisualOf,
  worksheetDrawingBoxOf,
  worksheetDrawingIntersectsViewport,
  worksheetGroupVisualsOf,
  worksheetPictureSourceOf,
  worksheetShapeVisualOf,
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

  it("keeps drawings that intersect the viewport and skips offscreen boxes", () => {
    expect(
      worksheetDrawingIntersectsViewport({ x: 95, y: 10, width: 20, height: 20 }, 100, 100),
    ).toBe(true);
    expect(
      worksheetDrawingIntersectsViewport({ x: -20, y: 10, width: 20, height: 20 }, 100, 100),
    ).toBe(true);
    expect(
      worksheetDrawingIntersectsViewport({ x: 101, y: 10, width: 20, height: 20 }, 100, 100),
    ).toBe(false);
    expect(
      worksheetDrawingIntersectsViewport({ x: 10, y: -21, width: 20, height: 20 }, 100, 100),
    ).toBe(false);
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

  it("projects a worksheet shape from its DrawingML properties", () => {
    expect(
      worksheetShapeVisualOf(
        {
          col: 1,
          row: 1,
          toCol: 3,
          toRow: 4,
          properties: {
            geometry: "roundRect",
            fill: { type: "solid", color: { value: "FF0000" } },
            outline: { width: "1pt", color: "000000" },
          },
          textBody: { text: "Quarterly" },
        },
        metrics,
      ),
    ).toMatchObject({
      kind: "shape",
      x: 42,
      y: 20,
      width: 128,
      height: 60,
      preset: "roundRect",
      fill: "FF0000",
      line: { width: 1.3333333333333333, color: "000000" },
      text: "Quarterly",
    });
  });

  it("projects a worksheet connector across its anchor box", () => {
    expect(
      worksheetConnectorVisualOf(
        {
          col: 1,
          row: 1,
          toCol: 3,
          toRow: 4,
          properties: { outline: { width: 9144, color: "336699" } },
        },
        metrics,
      ),
    ).toMatchObject({
      kind: "connector",
      x: 42,
      y: 20,
      width: 128,
      height: 60,
      line: { width: 0.96, color: "336699" },
    });
  });

  it("keeps connector line dressing and arrow ends in the visual projection", () => {
    expect(
      worksheetConnectorVisualOf(
        {
          col: 1,
          row: 1,
          toCol: 3,
          toRow: 4,
          properties: {
            outline: {
              width: "1pt",
              color: "336699",
              dash: "dashDot",
              cap: "round",
              join: "bevel",
              headEnd: { type: "triangle" },
              tailEnd: { type: "arrow" },
            },
          },
        },
        metrics,
      ),
    ).toMatchObject({
      line: {
        width: 1.3333333333333333,
        color: "336699",
        dash: "dashDot",
        cap: "round",
        join: "bevel",
        headEnd: { type: "triangle" },
        tailEnd: { type: "arrow" },
      },
    });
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

  it("maps grouped children through the child coordinate extent", () => {
    expect(
      worksheetGroupVisualsOf(
        {
          col: 1,
          row: 1,
          toCol: 3,
          toRow: 3,
          properties: {
            childOffsetX: 0,
            childOffsetY: 0,
            childExtentWidth: 952500,
            childExtentHeight: 952500,
          },
          shapes: [
            {
              properties: {
                x: 238125,
                y: 238125,
                width: 476250,
                height: 476250,
                geometry: "ellipse",
              },
              textBody: { text: "Grouped" },
            },
          ],
        },
        metrics,
      ),
    ).toMatchObject([
      {
        kind: "shape",
        x: 74,
        y: 30,
        width: 64,
        height: 20,
        preset: "ellipse",
        text: "Grouped",
      },
    ]);
  });

  it("preserves nested groups and source child order", () => {
    const visuals = worksheetGroupVisualsOf(
      {
        col: 1,
        row: 1,
        toCol: 5,
        toRow: 5,
        properties: {
          childExtentWidth: 952500,
          childExtentHeight: 952500,
        },
        childOrder: [30, 20],
        shapes: [{ shapeId: 20, properties: { x: 0, y: 0, width: 190500, height: 190500 } }],
        groups: [
          {
            shapeId: 30,
            properties: {
              x: 190500,
              y: 190500,
              width: 571500,
              height: 571500,
              childExtentWidth: 571500,
              childExtentHeight: 571500,
            },
            shapes: [{ properties: { x: 0, y: 0, width: 571500, height: 571500 } }],
          },
        ],
      },
      metrics,
    );

    expect(visuals).toHaveLength(2);
    expect(visuals[0]?.x).toBeCloseTo(93.2);
    expect(visuals[0]?.y).toBe(36);
    expect(visuals[0]?.width).toBeCloseTo(153.6);
    expect(visuals[0]?.height).toBe(48);
    expect(visuals[1]?.x).toBeCloseTo(42);
    expect(visuals[1]?.y).toBeCloseTo(20);
    expect(visuals[1]?.width).toBeCloseTo(51.2);
    expect(visuals[1]?.height).toBeCloseTo(16);
  });

  it("keeps grouped pictures visible when their package media is unavailable", () => {
    const visuals = worksheetGroupVisualsOf(
      {
        col: 1,
        row: 1,
        toCol: 3,
        toRow: 3,
        properties: { childExtentWidth: 952500, childExtentHeight: 952500 },
        images: [
          {
            rId: "rId1",
            shapeId: 7,
            extentCx: 476250,
            extentCy: 476250,
            properties: {
              x: 238125,
              y: 238125,
              width: 476250,
              height: 476250,
            },
          },
        ],
      },
      metrics,
    );

    expect(visuals).toEqual([
      {
        kind: "picture",
        x: 74,
        y: 30,
        width: 64,
        height: 20,
      },
    ]);
  });
});
