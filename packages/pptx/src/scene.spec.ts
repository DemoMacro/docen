// @vitest-environment happy-dom
import "./scene/walk.setup";
import { EMU_PER_PX, ptToPx } from "@docen/layout";
import type { LayoutDrawingMember } from "@docen/layout";
import { generatePresentation, parsePresentation, tableGridOf } from "@docen/pptx";
import type { PresentationOptions, SlideChild } from "@office-open/pptx";
import { describe, expect, it } from "vitest";

import { projectPresentation } from "./scene";
import { textBlocks } from "./scene/text";
import { memberAt, memberByPath, offsetMemberByPath, resizeMemberByPath } from "./scene/walk";

const project = (pres: PresentationOptions) => projectPresentation(pres);

function groupChildOf(child: SlideChild, index: number) {
  if (!("group" in child)) throw new Error("expected a group child");
  const member = child.group.children?.[index];
  if (!member) throw new Error("expected a group member");
  return member;
}

// 1×1 transparent PNG.
const png = Uint8Array.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0x0d, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 1,
  0, 0, 0, 1,
]);
const pngSrc = `data:image/png;base64,${btoa(String.fromCharCode(...png))}`;
const widePng = new Uint8Array(png);
new DataView(widePng.buffer).setUint32(16, 4);
new DataView(widePng.buffer).setUint32(20, 2);
const widePngSrc = `data:image/png;base64,${btoa(String.fromCharCode(...widePng))}`;

describe("slide size", () => {
  it("resolves the named classes at 96 dpi", () => {
    expect(project({ size: "16:9" })).toMatchObject({ widthPx: 1280, heightPx: 720 });
    expect(project({ size: "4:3" })).toMatchObject({ widthPx: 960, heightPx: 720 });
  });

  it("defaults to 16:9 when absent", () => {
    expect(project({})).toMatchObject({ widthPx: 1280, heightPx: 720 });
  });

  it("resolves an explicit EMU size", () => {
    expect(project({ size: { width: 9144000, height: 6858000 } })).toMatchObject({
      widthPx: 960,
      heightPx: 720,
    });
  });
});

describe("table grid", () => {
  it("reserves the full rectangle behind a merged origin", () => {
    const grid = tableGridOf({
      x: 0,
      y: 0,
      width: 1828800,
      columnWidths: [914400, 914400],
      rows: [
        { cells: [{ text: "merged", columnSpan: 2, rowSpan: 2 }] },
        { cells: [] },
        { cells: [{ text: "a" }, { text: "b" }] },
      ],
    });
    expect(grid.columns).toBe(2);
    expect(grid.origins).toEqual([
      expect.objectContaining({ row: 0, col: 0, spanW: 2, spanH: 2 }),
      expect.objectContaining({ row: 2, col: 0, spanW: 1, spanH: 1 }),
      expect.objectContaining({ row: 2, col: 1, spanW: 1, spanH: 1 }),
    ]);
  });

  it("keeps explicit vMerge continuations on their covered grid slots", () => {
    const grid = tableGridOf({
      x: 0,
      y: 0,
      width: 1828800,
      columnWidths: [457200, 457200, 457200, 457200],
      rows: [
        {
          cells: [
            { text: "a", rowSpan: 2 },
            { text: "b", rowSpan: 2 },
          ],
        },
        {
          cells: [
            { verticalMerge: "restart" },
            { verticalMerge: "restart" },
            { text: "c" },
            { text: "d" },
          ],
        },
      ],
    });
    expect(grid.columns).toBe(4);
    expect(grid.origins).toEqual([
      expect.objectContaining({ row: 0, col: 0, spanH: 2 }),
      expect.objectContaining({ row: 0, col: 1, spanH: 2 }),
      expect.objectContaining({ row: 1, col: 2 }),
      expect.objectContaining({ row: 1, col: 3 }),
    ]);
  });

  it("projects a cell's official text direction onto its paint payload", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              table: {
                x: 0,
                y: 0,
                width: 1828800,
                height: 914400,
                columnWidths: [914400, 914400],
                rows: [
                  {
                    height: 914400,
                    cells: [
                      { text: "90°", vertical: "vertical" },
                      { text: "270°", vertical: "vertical270" },
                    ],
                  },
                ],
              },
            },
          ],
        },
      ],
    });
    const member = slides[0]!.members[0]!;
    if (member.kind !== "table") throw new Error("expected a table member");
    const table = (member as Extract<LayoutDrawingMember, { kind: "table" }>).table as {
      rows: { cells: { textVertical?: string }[] }[];
    };
    expect(table.rows[0]!.cells[0]!.textVertical).toBe("vertical");
    expect(table.rows[0]!.cells[1]!.textVertical).toBe("vertical270");
  });

  it("mirrors logical table columns for right-to-left tables", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              table: {
                x: 0,
                y: 0,
                width: 1371600,
                height: 914400,
                rightToLeft: true,
                fill: { type: "solid", color: "FF0000" },
                columnWidths: [914400, 457200],
                rows: [{ cells: [{ text: "a" }, { text: "b" }] }],
              },
            },
          ],
        },
      ],
    });
    const member = slides[0]!.members[0]!;
    if (member.kind !== "table") throw new Error("expected a table member");
    const table = (member as Extract<LayoutDrawingMember, { kind: "table" }>).table as {
      columnWidthsPx: number[];
      fill?: string;
      rows: { cells: { col: number; sourceCol?: number; text?: string }[] }[];
    };
    expect(table.columnWidthsPx[0]).toBeCloseTo(48, 7);
    expect(table.columnWidthsPx[1]).toBeCloseTo(96, 7);
    expect(table.rows[0]!.cells.map((cell) => cell.col)).toEqual([1, 0]);
    expect(table.rows[0]!.cells.map((cell) => cell.sourceCol)).toEqual([0, 1]);
    expect(table.fill).toBe("FF0000");
  });

  it("mirrors RTL table side and diagonal borders with their cells", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              table: {
                x: 0,
                y: 0,
                width: 1371600,
                height: 914400,
                rightToLeft: true,
                columnWidths: [914400, 457200],
                rows: [
                  {
                    cells: [
                      {
                        text: "logical first",
                        borders: {
                          left: { width: 12700, color: "FF0000" },
                          right: { width: 12700, color: "00FF00" },
                          diagonalTopLeftToBottomRight: { width: 12700, color: "0000FF" },
                        },
                      },
                      {
                        text: "logical last",
                        borders: {
                          left: { width: 12700, color: "FFFF00" },
                          right: { width: 12700, color: "FF00FF" },
                          diagonalBottomLeftToTopRight: { width: 12700, color: "00FFFF" },
                        },
                      },
                    ],
                  },
                ],
              },
            },
          ],
        },
      ],
    });
    const member = slides[0]!.members[0]!;
    if (member.kind !== "table") throw new Error("expected a table member");
    const table = member.table as {
      rows: { cells: { sourceCol?: number; borders?: Record<string, { color?: string }> }[] }[];
    };
    const cells = table.rows[0]!.cells;
    expect(cells.find((cell) => cell.sourceCol === 0)?.borders).toMatchObject({
      left: { color: "00FF00" },
      right: { color: "FF0000" },
      diagonalBottomLeftToTopRight: { color: "0000FF" },
    });
    expect(cells.find((cell) => cell.sourceCol === 1)?.borders).toMatchObject({
      left: { color: "FF00FF" },
      right: { color: "FFFF00" },
      diagonalTopLeftToBottomRight: { color: "00FFFF" },
    });
  });

  it("projects a table frame's outer shadow", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              table: {
                x: 0,
                y: 0,
                width: 1828800,
                height: 914400,
                columnWidths: [914400, 914400],
                rows: [{ cells: [{ text: "a" }, { text: "b" }] }],
                effects: {
                  outerShadow: {
                    distance: 914400,
                    direction: 0,
                    blurRadius: 914400,
                    color: { value: "000000" },
                  },
                },
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members[0]).toMatchObject({
      kind: "table",
      shadow: { x: 96, y: 0, blur: 96, color: "000000" },
    });
  });

  it("treats absorbed cells inside a declared span as duplicates, not columns", () => {
    // The WPS spelling: the origin declares gridSpan and the region's own
    // slots repeat hMerge="1" — the row must stay at the declared width.
    const grid = tableGridOf({
      x: 0,
      y: 0,
      width: 1828800,
      columnWidths: [457200, 457200, 457200, 457200],
      rows: [
        {
          cells: [
            { text: "wide", columnSpan: 2 },
            { horizontalMerge: "restart" },
            { text: "right" },
          ],
        },
        { cells: [{ text: "a" }, { text: "b" }, { text: "c" }, { text: "d" }] },
      ],
    });
    expect(grid.columns).toBe(4);
    expect(grid.origins).toEqual([
      expect.objectContaining({ row: 0, col: 0, spanW: 2 }),
      expect.objectContaining({ row: 0, col: 2, spanW: 1 }),
      expect.objectContaining({ row: 1, col: 0 }),
      expect.objectContaining({ row: 1, col: 1 }),
      expect.objectContaining({ row: 1, col: 2 }),
      expect.objectContaining({ row: 1, col: 3 }),
    ]);
  });

  it("widens a span-less origin across its bare hMerge chain", () => {
    const grid = tableGridOf({
      x: 0,
      y: 0,
      width: 1828800,
      columnWidths: [609600, 609600, 609600],
      rows: [{ cells: [{ text: "origin" }, { horizontalMerge: "restart" }, { text: "tail" }] }],
    });
    expect(grid.columns).toBe(3);
    expect(grid.origins).toEqual([
      expect.objectContaining({ row: 0, col: 0, spanW: 2 }),
      expect.objectContaining({ row: 0, col: 2, spanW: 1 }),
    ]);
  });

  it("absorbs bare vMerge chains into the origin above", () => {
    const grid = tableGridOf({
      x: 0,
      y: 0,
      width: 914400,
      columnWidths: [457200, 457200],
      rows: [
        { cells: [{ text: "top" }, { text: "x" }] },
        { cells: [{ verticalMerge: "restart" }, { text: "y" }] },
        { cells: [{ verticalMerge: "restart" }, { text: "z" }] },
      ],
    });
    expect(grid.origins).toEqual([
      expect.objectContaining({ row: 0, col: 0, spanH: 3 }),
      expect.objectContaining({ row: 0, col: 1 }),
      expect.objectContaining({ row: 1, col: 1 }),
      expect.objectContaining({ row: 2, col: 1 }),
    ]);
  });
});

describe("shape projection", () => {
  it("projects shape flips and slide color mapping overrides", () => {
    const { slides } = project({
      masters: [
        {
          name: "master",
          theme: { colorScheme: { light1: "FFFFFF", accent1: "4472C4" } },
        },
      ],
      slides: [
        {
          colorMappingOverride: {
            kind: "override",
            colorMapping: { background1: "accent1" },
          },
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 914400,
                height: 914400,
                flipHorizontal: true,
                flipVertical: true,
                properties: { fill: { type: "solid", color: { value: "bg1" } } },
              },
            },
          ],
        },
      ],
    });
    const member = slides[0]!.members[0]!;

    expect(member).toMatchObject({ flipH: true, flipV: true, fill: "4472C4" });
  });

  it("applies layout theme and color mapping overrides before slide overrides", () => {
    const { slides } = project({
      masters: [
        {
          name: "master",
          theme: {
            colorScheme: { accent1: "4472C4", accent2: "70AD47" },
            formatScheme: {
              backgroundFillStyles: [{ type: "solid", color: { value: "accent1" } }],
              fillStyles: [],
              lineStyles: [],
              effectStyles: [],
            },
          },
          layouts: [
            {
              type: "title",
              themeOverride: {
                colorScheme: { accent1: "FF0000" },
                formatScheme: {
                  backgroundFillStyles: [{ type: "solid", color: { value: "accent2" } }],
                  fillStyles: [],
                  lineStyles: [],
                  effectStyles: [],
                },
              },
              colorMappingOverride: {
                kind: "override",
                colorMapping: { background1: "accent1" },
              },
            },
          ],
        },
      ],
      slides: [
        {
          master: "master",
          layout: "title",
          background: { reference: { index: 1001, color: { value: "bg1" } } },
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 914400,
                height: 914400,
                properties: { fill: { type: "solid", color: { value: "bg1" } } },
              },
            },
          ],
        },
      ],
    });

    expect(slides[0]!.members[0]).toMatchObject({ fill: "FF0000" });
    expect(slides[0]!.background).toEqual({ kind: "solid", color: "70AD47" });
  });
});

describe("shapes", () => {
  it("projects a full 0.15 SmartArt layout definition by its unique id", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              smartart: {
                x: 0,
                y: 0,
                width: 1828800,
                height: 914400,
                nodes: [{ text: "One" }],
                layout: {
                  uniqueId: "urn:microsoft.com/office/officeart/2005/8/layout/list1",
                  layoutNode: { name: "linear" },
                },
              },
            },
          ],
        },
      ],
    });
    const member = slides[0]!.members[0]!;
    expect(member).toMatchObject({ kind: "smartArt", layout: "list1" });
  });

  it("projects the first alternate branch and locked-canvas children", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              alternateContent: {
                choices: [
                  {
                    requires: "p14",
                    child: {
                      shape: {
                        x: 0,
                        y: 0,
                        width: 914400,
                        height: 914400,
                        properties: { geometry: "ellipse" },
                      },
                    },
                  },
                ],
                fallback: {
                  shape: { x: 0, y: 0, width: 1, height: 1 },
                },
              },
            },
            {
              lockedCanvas: {
                x: 914400,
                y: 0,
                width: 914400,
                height: 914400,
                children: [
                  {
                    x: 914400,
                    y: 0,
                    width: 914400,
                    height: 914400,
                    geometry: "roundRect",
                  },
                ],
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members).toEqual([
      expect.objectContaining({ kind: "shape", preset: "ellipse" }),
      expect.objectContaining({ kind: "shape", preset: "roundRect" }),
    ]);
  });

  it("prefers a renderable alternate fallback over an opaque extension", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              alternateContent: {
                choices: [
                  {
                    requires: "p14",
                    child: { rawXml: "<p14:extension />" },
                  },
                ],
                fallback: {
                  shape: { x: 0, y: 0, width: 914400, height: 914400 },
                },
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members).toEqual([expect.objectContaining({ kind: "shape" })]);
  });

  it("derives SmartArt fallback nodes from the complete 0.15 data model", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              smartart: {
                x: 0,
                y: 0,
                width: 1828800,
                height: 914400,
                nodes: [],
                dataModel: {
                  points: [
                    { modelId: "1", type: "node", text: "Root" },
                    { modelId: "2", type: "node", textBody: { text: "Child" } },
                  ],
                  connections: [
                    { modelId: "c1", sourceId: "0", destinationId: "1", type: "parOf" },
                    { modelId: "c2", sourceId: "1", destinationId: "2", type: "parOf" },
                  ],
                },
              },
            },
          ],
        },
      ],
    });
    const member = slides[0]!.members[0]!;
    if (member.kind !== "smartArt") throw new Error("expected SmartArt");
    expect(member.nodes).toEqual([{ text: "Root", children: [{ text: "Child", children: [] }] }]);
  });

  it("honors chart-owned theme overrides and hidden graphic frames", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              table: {
                x: 0,
                y: 0,
                width: 914400,
                height: 914400,
                columnWidths: [457200],
                rows: [{ cells: [{ text: "Hidden" }] }],
                hidden: true,
              },
            },
            {
              chart: {
                x: 0,
                y: 0,
                width: 914400,
                height: 914400,
                type: "column",
                series: [{ name: "Series", values: [1] }],
                shapeProperties: {
                  outline: { type: "solidFill", color: { value: "accent1" }, width: 12700 },
                },
                themeOverride: {
                  options: { colorScheme: { accent1: "FF0000" } },
                  path: "ppt/theme/themeOverride1.xml",
                },
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members).toHaveLength(1);
    const member = slides[0]!.members[0]!;
    if (member.kind !== "chart") throw new Error("expected a chart member");
    expect(member.accents?.[0]).toBe("FF0000");
    const chart = member.chart as {
      shapeProperties?: { outline?: { color?: string } };
    };
    expect(chart.shapeProperties?.outline?.color).toBe("FF0000");
  });

  it("projects a box preset as a shape member with paint", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              shape: {
                x: 952500,
                y: 952500,
                width: 1905000,
                height: 952500,
                properties: {
                  geometry: "roundRect",
                  fill: { type: "solid", color: "FF0000" },
                  outline: { width: 12700, color: "000000" },
                },
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members).toEqual([
      {
        kind: "shape",
        x: 100,
        y: 100,
        width: 200,
        height: 100,
        preset: "roundRect",
        sourceChildIndex: 0,
        fill: "FF0000",
        line: { px: expect.closeTo(1.333, 2), color: "000000" },
      },
    ]);
  });

  it("expands a non-box preset through the evaluator into path members", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 952500,
                height: 952500,
                properties: { geometry: "heart", fill: "FF0000" },
              },
            },
          ],
        },
      ],
    });
    const members = slides[0]!.members;
    expect(members.length).toBeGreaterThan(0);
    expect(members.every((m) => m.kind === "path")).toBe(true);
    expect(members.every((m) => m.x === 0 && m.width === 100 && m.height === 100)).toBe(true);
    expect(members.some((m) => m.kind === "path" && m.fill === "FF0000")).toBe(true);
  });

  it("scales font size and relative spacing while preserving fixed line spacing", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 1905000,
                height: 952500,
                textBody: {
                  bodyProperties: { normAutofit: { fontScale: 80000, lnSpcReduction: 25000 } },
                  paragraphs: [
                    {
                      properties: { lineSpacingPoints: 30 },
                      children: [{ text: "Fit", size: 30 }],
                    },
                    { properties: { defaultRunProperties: { size: 30 } }, children: ["Default"] },
                    {
                      properties: { lineSpacingPercent: 110 },
                      children: [{ text: "Relative", size: 30 }],
                    },
                  ],
                },
              },
            },
          ],
        },
      ],
    });

    const member = slides[0]?.members[0];
    if (member?.kind !== "textBox") throw new Error("expected a text box member");
    expect(member.blocks).toMatchObject([
      {
        inline: [{ text: "Fit", style: { sizePx: 32 } }],
        spacing: { lineHeight: { rule: "exact", px: 40 } },
      },
      { inline: [{ text: "Default", style: { sizePx: 32 } }] },
      {
        inline: [{ text: "Relative", style: { sizePx: 32 } }],
        spacing: { lineHeight: { rule: "exact", px: expect.closeTo(32.64, 4) } },
      },
    ]);
    const second = member.blocks[1];
    expect(second?.kind === "paragraph" && second.spacing?.lineHeight).toMatchObject({
      rule: "exact",
      px: expect.closeTo(28.8),
    });
  });

  it("inherits missing placeholder geometry from the matching layout", () => {
    const slideChild: SlideChild = {
      shape: {
        placeholder: "title",
        textBody: {
          paragraphs: [
            {
              children: [
                {
                  text: "placeholder",
                  fill: { type: "solid", color: { value: "accent1" } },
                },
              ],
            },
          ],
        },
      },
    };
    const pres = {
      masters: [
        {
          name: "test",
          theme: { colorScheme: { accent1: "112233" } } as never,
          layouts: [
            {
              layoutId: 1,
              placeholders: {
                title: { x: 952500, y: 1905000, width: 1905000, height: 952500 },
              },
            },
          ],
        },
      ],
      slides: [{ master: "test", children: [slideChild] }],
    } as PresentationOptions;

    const { slides } = project(pres);
    const member = slides[0]!.members[0]!;
    expect(member).toMatchObject({
      x: 952500 / EMU_PER_PX,
      y: 1905000 / EMU_PER_PX,
      width: 1905000 / EMU_PER_PX,
      height: 952500 / EMU_PER_PX,
    });
    if (member.kind !== "textBox") throw new Error("expected a text box member");
    const block = member.blocks[0] as unknown as {
      inline: { text: string; style: { color?: string } }[];
    };
    const run = block.inline[0]!;
    expect(run.text).toBe("placeholder");
    expect(run.style.color).toBe("112233");
    expect(slideChild.shape.x).toBeUndefined();
  });

  it("does not turn a plain shape into an object-placeholder inheritor", () => {
    const { slides } = project({
      masters: [
        {
          name: "test",
          layouts: [
            {
              layoutId: 1,
              placeholders: {
                object: {
                  x: 952500,
                  y: 1905000,
                  width: 1905000,
                  height: 952500,
                  textBody: {
                    listStyle: {
                      levels: [{ bullet: { type: "char" } }],
                    },
                  },
                },
              },
            },
          ],
        },
      ],
      slides: [
        {
          master: "test",
          children: [
            {
              shape: {
                x: 952500,
                y: 1905000,
                width: 1905000,
                height: 952500,
                textBody: {
                  paragraphs: [{ children: [{ text: "plain" }] }],
                },
              },
            },
          ],
        },
      ],
    });

    const member = slides[0]!.members[0]!;
    if (member.kind !== "textBox") throw new Error("expected a text box member");
    const block = member.blocks[0] as unknown as {
      inline: { kind: string; text?: string }[];
    };
    expect(block.inline).toHaveLength(1);
    expect(block.inline[0]).toMatchObject({ kind: "text", text: "plain" });
  });

  it("projects layout/master non-placeholders and inherits layout backgrounds", () => {
    const { slides } = project({
      masters: [
        {
          name: "test",
          background: { fill: { type: "solid", color: "112233" } },
          children: [
            {
              shape: {
                x: 952500,
                y: 0,
                width: 952500,
                height: 952500,
                properties: { geometry: "rect", fill: "00FF00" },
              },
            },
          ],
          layouts: [
            {
              layoutId: 1,
              children: [
                {
                  shape: {
                    x: 0,
                    y: 0,
                    width: 952500,
                    height: 952500,
                    properties: { geometry: "rect", fill: "FF0000" },
                  },
                },
              ],
            },
          ],
        },
      ] as never,
      slides: [{ master: "test", layout: "layout:1" }],
    });
    expect(slides[0]!.background).toEqual({ kind: "solid", color: "112233" });
    expect(slides[0]!.members).toMatchObject([{ fill: "FF0000" }, { fill: "00FF00" }]);
  });

  it("suppresses indexed layout placeholders that carry prompt text", () => {
    const { slides } = project({
      masters: [
        {
          name: "test",
          layouts: [
            {
              layoutId: 1,
              children: [
                {
                  shape: {
                    placeholderIndex: 1,
                    x: 0,
                    y: 0,
                    width: 952500,
                    height: 952500,
                    textBody: { paragraphs: [{ children: [{ text: "prompt" }] }] },
                  },
                },
              ],
            },
          ],
        },
      ] as never,
      slides: [{ master: "test", layout: "layout:1" }],
    });
    expect(slides[0]!.members).toEqual([]);
  });

  it("matches two content placeholders by layout index when the slide omits their type", () => {
    const boxes = [1, 2].map((index) => ({
      shape: {
        placeholder: "object" as const,
        placeholderIndex: index,
        x: index * 952500,
        y: 0,
        width: 952500,
        height: 952500,
      },
    }));
    const { slides } = project({
      masters: [{ name: "Deck", layouts: [{ layoutId: 1, children: boxes }] }],
      slides: [
        {
          master: "Deck",
          layout: "layout:1",
          children: [2, 1].map((index) => ({
            shape: { placeholderIndex: index, textBody: { text: `Slot ${index}` } },
          })),
        },
      ],
    });
    expect(slides[0]?.members).toMatchObject([
      { x: 200, width: 100 },
      { x: 100, width: 100 },
    ]);
  });

  it("inherits an untyped layout content placeholder from the master body", () => {
    const child = { shape: { placeholderIndex: 1, textBody: { text: "Content" } } };
    const { slides } = project({
      masters: [
        {
          name: "Deck",
          placeholders: {
            body: { x: 952500, y: 1905000, width: 4762500, height: 2857500 },
          },
          layouts: [{ layoutId: 1, children: [{ shape: { placeholderIndex: 1 } }] }],
        },
      ],
      slides: [{ master: "Deck", layout: "layout:1", children: [child] }],
    });

    expect(slides[0]?.members).toMatchObject([
      { kind: "textBox", x: 100, y: 200, width: 500, height: 300 },
    ]);
    expect(child.shape).not.toHaveProperty("width");
  });

  it("matches an omitted slide placeholder index to the default layout slot", () => {
    const { slides } = project({
      masters: [
        {
          name: "Deck",
          layouts: [
            {
              layoutId: 1,
              children: [
                {
                  shape: {
                    placeholder: "title",
                    x: 95250,
                    y: 190500,
                    width: 4762500,
                    height: 952500,
                  },
                },
              ],
            },
          ],
        },
      ],
      slides: [
        {
          master: "Deck",
          layout: "layout:1",
          children: [{ shape: { placeholder: true, textBody: { text: "Title" } } }],
        },
      ],
    });

    expect(slides[0]?.members).toMatchObject([
      { kind: "textBox", x: 10, y: 20, width: 500, height: 100 },
    ]);
  });

  it("keeps slide-level title overrides while inheriting the layout font size", () => {
    const { slides } = project({
      masters: [
        {
          name: "Deck",
          layouts: [
            {
              layoutId: 1,
              placeholders: {
                title: {
                  x: 0,
                  y: 0,
                  width: 4762500,
                  height: 1905000,
                  textBody: {
                    listStyle: {
                      levels: [{ alignment: "center", defaultRunProperties: { size: 24 } }],
                    },
                  },
                },
              },
            },
          ],
        },
      ],
      slides: [
        {
          master: "Deck",
          layout: "layout:1",
          children: [
            {
              shape: {
                placeholder: "title",
                textBody: {
                  listStyle: { levels: [{ alignment: "right" }] },
                  paragraphs: [{ children: [{ text: "Title" }] }],
                },
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]?.members[0]).toMatchObject({
      blocks: [{ align: "right", inline: [{ style: { sizePx: 32 } }] }],
    });
  });

  it("resolves centered title placeholders by public type", () => {
    const { slides } = project({
      masters: [
        {
          name: "test",
          layouts: [
            {
              layoutId: 1,
              placeholders: { title: { x: 952500, y: 952500, width: 4762500, height: 1905000 } },
            },
          ],
        },
      ] as never,
      slides: [
        {
          master: "test",
          layout: "layout:1",
          children: [
            {
              shape: {
                placeholder: "centerTitle",
                textBody: { paragraphs: [{ children: [{ text: "Title" }] }] },
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members).toMatchObject([
      {
        x: 100,
        y: 100,
        width: 500,
        height: 200,
        anchor: "center",
        blocks: [{ align: "center", inline: [{ style: { sizePx: 58.666666666666664 } }] }],
      },
    ]);
  });

  it("inherits cached furniture text and injects header-footer fields", () => {
    const { slides } = project({
      firstSlideNum: 5,
      masters: [
        {
          name: "test",
          layouts: [
            {
              layoutId: 1,
              placeholders: {
                footer: {
                  x: 952500,
                  y: 6286500,
                  width: 2857500,
                  height: 365125,
                  textBody: { text: "Master footer" },
                },
                slideNumber: { x: 6286500, y: 6286500, width: 1905000, height: 365125 },
              },
            },
          ],
          children: [
            {
              shape: {
                placeholder: "footer",
                x: 952500,
                y: 6286500,
                width: 2857500,
                height: 365125,
                textBody: { text: "Master footer" },
              },
            },
          ],
        },
      ],
      slides: [
        {
          master: "test",
          layout: "layout:1",
          headerFooter: { slideNumber: true },
          children: [
            {
              shape: {
                placeholder: "footer",
                textBody: { paragraphs: [{ children: [{ text: "" }] }] },
              },
            },
          ],
        },
      ],
    });
    const textOf = (index: number) => {
      const member = slides[0]!.members[index];
      if (member?.kind !== "textBox") return "";
      return member.blocks
        .flatMap((block) =>
          block.kind === "paragraph"
            ? block.inline.filter((item) => item.kind === "text").map((item) => item.text)
            : [],
        )
        .join("");
    };
    expect(textOf(0)).toBe("Master footer");
    expect(textOf(1)).toBe("5");
  });

  it("supplies a styleless outline width from the theme line style", () => {
    const { slides } = project({
      masters: [
        {
          name: "test",
          theme: {
            colorScheme: { accent1: "C00000" },
            formatScheme: {
              lineStyles: [{ width: 12700, color: { value: "accent1" } }],
              fillStyles: [],
              effectStyles: [],
            },
          },
        },
      ] as never,
      slides: [
        {
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 952500,
                height: 952500,
                properties: { geometry: "rect", outline: { color: "C00000" } },
                style: { lineReference: { index: 1, color: { value: "accent1" } } },
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members[0]).toMatchObject({
      line: { px: 12700 / EMU_PER_PX, color: "C00000" },
    });
  });

  it("projects a text-carrying shape as a text box with silhouette and blocks", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              shape: {
                x: 952500,
                y: 1905000,
                width: 1905000,
                height: 1905000,
                properties: { geometry: "ellipse", fill: "EEEEEE" },
                textBody: {
                  bodyProperties: { anchor: "center" },
                  paragraphs: [
                    {
                      properties: { alignment: "center", spaceBefore: 6 },
                      children: [
                        { text: "Hello", bold: true, size: 24, font: "Arial", fill: "111111" },
                        { break: true },
                        "world",
                      ],
                    },
                  ],
                },
              },
            },
          ],
        },
      ],
    });
    const members = slides[0]!.members;
    expect(members[0]!.kind).toBe("textBox");
    const tb = members[0]! as Extract<(typeof members)[number], { kind: "textBox" }>;
    expect(tb.x).toBe(100);
    expect(tb.y).toBe(200);
    expect(tb.preset).toBe("ellipse");
    expect(tb.d).toBeUndefined(); // a box preset paints natively — no silhouette
    expect(tb.anchor).toBe("center");
    // The DrawingML default insets plus the ellipse's text-rect shrink.
    expect(tb.insets!.left).toBeGreaterThan(9.6);
    const para = tb.blocks[0]! as Extract<(typeof tb.blocks)[number], { kind: "paragraph" }>;
    expect(para.align).toBe("center");
    expect(para.spacing).toEqual({
      beforePx: 0,
      afterPx: 0,
      lineHeight: { rule: "exact", px: 38.4 },
    });
    expect(para.inline).toHaveLength(3);
    const [run, br, text] = para.inline;
    expect(run).toMatchObject({
      kind: "text",
      text: "Hello",
      style: { bold: true, sizePx: 32, family: "Arial", color: "111111" },
    });
    expect(br).toEqual({ kind: "break" });
    expect(text).toMatchObject({ kind: "text", text: "world" });
  });

  it("keeps a text-carrying shape's rotation on its whole text box", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 952500,
                height: 952500,
                rotation: 30,
                properties: { geometry: "rect" },
                textBody: { paragraphs: [{ text: "Spin" }] },
              },
            },
          ],
        },
      ],
    });
    const [member] = slides[0]!.members;
    expect(member).toMatchObject({
      kind: "textBox",
      rotation: 30,
      rotationAbout: "center",
    });
  });
});

describe("custom geometry", () => {
  it("projects literal custGeom paths as scalable outlines", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 10 * EMU_PER_PX,
                height: 5 * EMU_PER_PX,
                properties: {
                  customGeometry: {
                    pathList: [
                      {
                        w: 10 * EMU_PER_PX,
                        h: 5 * EMU_PER_PX,
                        fill: "none",
                        stroke: true,
                        commands: [
                          { command: "moveTo", point: { x: "0", y: "0" } },
                          {
                            command: "lineTo",
                            point: { x: String(10 * EMU_PER_PX), y: String(5 * EMU_PER_PX) },
                          },
                        ],
                      },
                    ],
                  },
                  fill: { type: "none" },
                  outline: { width: 12700, color: "262626" },
                },
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]?.members).toEqual([
      expect.objectContaining({
        kind: "path",
        x: 0,
        y: 0,
        width: 10,
        height: 5,
        d: expect.stringContaining("L 10.000 5.000"),
        line: expect.objectContaining({ color: "262626", px: 4 / 3 }),
      }),
    ]);
  });
});

describe("lines and connectors", () => {
  it("encodes endpoint direction in the diagonal", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              line: {
                x1: 952500,
                y1: 952500,
                x2: 1905000,
                y2: 1905000,
                properties: { outline: { width: 12700, color: "000000" } },
              },
            },
            {
              line: {
                x1: 952500,
                y1: 1905000,
                x2: 1905000,
                y2: 952500,
                properties: { outline: { width: 12700 } },
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members[0]).toMatchObject({
      kind: "path",
      x: 100,
      y: 100,
      d: "M 0 0 L 100 100",
    });
    // The second line rises: its start sits at the box's bottom-left.
    expect(slides[0]!.members[1]).toMatchObject({
      kind: "path",
      x: 100,
      y: 100,
      d: "M 0 100 L 100 0",
    });
  });

  it("preserves line rotation in the projected path", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              line: {
                x1: 0,
                y1: 0,
                x2: 952500,
                y2: 0,
                rotation: 90,
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members[0]).toMatchObject({ kind: "path", rotation: 90 });
  });

  it("expands stroke end arrows into their own members", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              line: {
                x1: 0,
                y1: 0,
                x2: 952500,
                y2: 0,
                properties: {
                  outline: {
                    width: 12700,
                    color: "000000",
                    tailEnd: { type: "triangle" },
                  },
                },
              },
            },
          ],
        },
      ],
    });
    const members = slides[0]!.members;
    expect(members).toHaveLength(2);
    expect(members[1]!.kind).toBe("path");
    // The arrow sits at the line's far end, its own fill member.
    expect(members[1]!.x).toBeGreaterThan(90);
  });

  it("mirrors bent connectors when endpoint pairs run reversed", () => {
    const connector = (x1: number, y1: number, x2: number, y2: number) => ({
      connector: {
        x1,
        y1,
        x2,
        y2,
        properties: { geometry: "bentConnector3" as const, outline: { width: 12700 } },
      },
    });
    const { slides } = project({
      slides: [
        {
          children: [
            connector(0, 0, 1905000, 952500),
            connector(1905000, 952500, 0, 0),
            connector(0, 952500, 1905000, 0),
          ],
        },
      ],
    });
    const [forward, reversed, vertical] = slides[0]!.members;
    const pathDataOf = (member: typeof forward | undefined) => {
      if (member?.kind !== "path") throw new Error("expected a path member");
      return member.d;
    };
    expect(forward).toMatchObject({ kind: "path", x: 0, y: 0, width: 200, height: 100 });
    expect("flipH" in forward && forward.flipH).toBe(false);
    expect("flipV" in forward && forward.flipV).toBe(false);
    expect(reversed).toMatchObject({
      kind: "path",
      x: 0,
      y: 0,
      width: 200,
      height: 100,
      flipH: true,
      flipV: true,
    });
    expect(pathDataOf(reversed)).toBe(pathDataOf(forward));
    expect(vertical).toMatchObject({
      kind: "path",
      x: 0,
      y: 0,
      width: 200,
      height: 100,
      flipV: true,
    });
    expect("flipH" in vertical && vertical.flipH).toBe(false);
  });

  it("supplies a connector width from its theme line style", () => {
    const { slides } = project({
      masters: [
        {
          name: "test",
          theme: {
            colorScheme: { accent1: "C00000" },
            formatScheme: {
              lineStyles: [{ width: 25400, color: { value: "accent1" } }],
              fillStyles: [],
              effectStyles: [],
            },
          },
        },
      ] as never,
      slides: [
        {
          children: [
            {
              connector: {
                x1: 0,
                y1: 0,
                x2: 952500,
                y2: 0,
                properties: { geometry: "bentConnector3" as const, outline: { color: "C00000" } },
                style: { lineReference: { index: 1, color: { value: "accent1" } } },
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members[0]).toMatchObject({
      kind: "path",
      line: { px: 25400 / EMU_PER_PX, color: "C00000" },
    });
  });
});

describe("groups", () => {
  it("maps hits through nested group offsets", () => {
    const child: SlideChild = {
      group: {
        x: 200 * EMU_PER_PX,
        y: 0,
        width: 300 * EMU_PER_PX,
        height: 100 * EMU_PER_PX,
        childOffsetX: 0,
        childOffsetY: 0,
        childExtentWidth: 300 * EMU_PER_PX,
        childExtentHeight: 100 * EMU_PER_PX,
        children: [
          {
            group: {
              x: 50 * EMU_PER_PX,
              y: 0,
              width: 100 * EMU_PER_PX,
              height: 100 * EMU_PER_PX,
              childOffsetX: 0,
              childOffsetY: 0,
              childExtentWidth: 100 * EMU_PER_PX,
              childExtentHeight: 100 * EMU_PER_PX,
              children: [
                {
                  shape: {
                    x: 10 * EMU_PER_PX,
                    y: 10 * EMU_PER_PX,
                    width: 20 * EMU_PER_PX,
                    height: 20 * EMU_PER_PX,
                    properties: { geometry: "rect", fill: "00FF00" },
                  },
                },
              ],
            },
          },
        ],
      },
    };
    const { slides } = project({ slides: [{ children: [child] }] });

    expect(memberAt(child, 270, 20)).toMatchObject({ path: [0, 0], x: 260, y: 10 });
    expect(memberByPath(child, [0, 0])).toMatchObject({ x: 260, y: 10, width: 20, height: 20 });
    expect(slides[0]?.members[0]).toMatchObject({ x: 260, y: 10, width: 20, height: 20 });
  });

  it("maps children through chOff/chExt scaling and addresses them", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              group: {
                x: 1905000,
                y: 952500,
                width: 1905000,
                height: 952500,
                childOffsetX: 0,
                childOffsetY: 0,
                childExtentWidth: 3810000,
                childExtentHeight: 1905000,
                children: [
                  {
                    shape: {
                      x: 0,
                      y: 0,
                      width: 952500,
                      height: 952500,
                      properties: { geometry: "rect", fill: "00FF00" },
                    },
                  },
                ],
              },
            },
          ],
        },
      ],
    });
    const [m] = slides[0]!.members;
    // The child at (0,0) in a 2×-compressed space lands at the group origin,
    // its extent scaled by 0.5.
    expect(m).toMatchObject({
      kind: "shape",
      x: 200,
      y: 100,
      width: 50,
      height: 50,
      childPath: [0, 0],
    });
  });

  it("mirrors grouped children and inverts their content flips", () => {
    const child: SlideChild = {
      group: {
        x: 0,
        y: 0,
        width: 1905000,
        height: 952500,
        childOffsetX: 0,
        childOffsetY: 0,
        childExtentWidth: 1905000,
        childExtentHeight: 952500,
        flipHorizontal: true,
        children: [
          {
            shape: {
              x: 100 * EMU_PER_PX,
              y: 0,
              width: 100 * EMU_PER_PX,
              height: 100 * EMU_PER_PX,
              properties: { geometry: "rect", fill: "00FF00" },
            },
          },
          {
            picture: {
              x: 0,
              y: 0,
              width: 50 * EMU_PER_PX,
              height: 100 * EMU_PER_PX,
              type: "png",
              data: png,
              flipHorizontal: true,
            },
          },
        ],
      },
    };
    const { slides } = project({ slides: [{ children: [child] }] });
    expect(slides[0]!.members[0]).toMatchObject({
      kind: "shape",
      x: 0,
      width: 100,
      flipH: true,
    });
    expect(slides[0]!.members[1]).toMatchObject({
      kind: "picture",
      x: 150,
      width: 50,
      flipH: false,
    });
    expect(memberAt(child, 25, 50)?.path).toEqual([0]);
    expect(memberAt(child, 175, 50)?.path).toEqual([1]);
    expect(memberByPath(child, [0])).toMatchObject({ x: 0, width: 100 });
    expect(memberByPath(child, [1])).toMatchObject({ x: 150, width: 50 });
  });

  it("hits members and resolves them by path in slide-absolute px", () => {
    const child: SlideChild = {
      group: {
        x: 2540000,
        y: 1905000,
        width: 5080000,
        height: 3810000,
        childOffsetX: 0,
        childOffsetY: 0,
        childExtentWidth: 2540000,
        childExtentHeight: 1905000,
        children: [
          {
            shape: {
              x: 0,
              y: 0,
              width: 1270000,
              height: 952500,
              properties: { geometry: "rect", fill: "FF0000" },
            },
          },
          {
            shape: {
              x: 1270000,
              y: 952500,
              width: 1270000,
              height: 952500,
              properties: { geometry: "rect", fill: "00B050" },
            },
          },
        ],
      },
    };
    // The 2× scale maps the red child onto the group's top-left quadrant
    // (266.67,200 → 533.33,400 in slide px).
    const red = memberAt(child, 400, 300);
    expect(red).toMatchObject({
      path: [0],
      x: 2540000 / 9525,
      y: 200,
      width: 2540000 / 9525,
      height: 200,
    });
    expect(red?.scale).toEqual({ sx: 2, sy: 2 });
    // The point between the two members hits nothing (the group itself).
    expect(memberAt(child, 400, 500)).toBeNull();
    const green = memberByPath(child, [1]);
    expect(green).toMatchObject({
      path: [1],
      x: 5080000 / 9525,
      y: 400,
      width: 2540000 / 9525,
      height: 200,
    });
    expect(memberByPath(child, [9])).toBeNull();

    // The dragged slide-space box divides back through the group's 2×
    // affine before landing on the member's own child-space geometry.
    resizeMemberByPath(child, [1], { x: 600, y: 300, width: 300, height: 150 });
    const resized = groupChildOf(child, 1);
    if (!("shape" in resized)) throw new Error("expected a shape member");
    expect(resized.shape).toMatchObject({
      x: (500 / 3) * 9525,
      y: 50 * 9525,
      width: 150 * 9525,
      height: 75 * 9525,
    });
    expect(memberByPath(child, [1])).toMatchObject({
      x: 600,
      y: 300,
      width: 300,
      height: 150,
    });
  });

  it("skips hidden members during nested hit testing", () => {
    const child: SlideChild = {
      group: {
        x: 0,
        y: 0,
        width: 952500,
        height: 952500,
        childOffsetX: 0,
        childOffsetY: 0,
        childExtentWidth: 952500,
        childExtentHeight: 952500,
        children: [{ shape: { x: 0, y: 0, width: 952500, height: 952500, hidden: true } }],
      },
    };

    expect(memberAt(child, 50, 50)).toBeNull();
  });

  it("tests a rotated member's real box, not its axis-aligned bounds", () => {
    const child: SlideChild = {
      group: {
        x: 0,
        y: 0,
        width: 952500,
        height: 190500,
        childOffsetX: 0,
        childOffsetY: 0,
        childExtentWidth: 952500,
        childExtentHeight: 190500,
        children: [
          {
            shape: {
              x: 0,
              y: 0,
              width: 952500,
              height: 190500,
              rotation: 90,
              properties: { geometry: "rect" },
            },
          },
        ],
      },
    };

    expect(memberAt(child, 90, 10)).toBeNull();
    expect(memberAt(child, 50, 50)).toMatchObject({ path: [0] });
  });

  it("resizes a line member through the group map without flipping it", () => {
    const child: SlideChild = {
      group: {
        x: 0,
        y: 0,
        width: 5080000,
        height: 3810000,
        childOffsetX: 0,
        childOffsetY: 0,
        childExtentWidth: 2540000,
        childExtentHeight: 1905000,
        children: [
          {
            line: {
              x1: 0,
              y1: 0,
              x2: 1270000,
              y2: 952500,
            },
          },
        ],
      },
    };
    resizeMemberByPath(child, [0], { x: 100, y: 50, width: 300, height: 150 });
    const line = groupChildOf(child, 0);
    if (!("line" in line)) throw new Error("expected a line member");
    expect(line.line).toMatchObject({
      x1: 50 * 9525,
      y1: 25 * 9525,
      x2: 200 * 9525,
      y2: 100 * 9525,
    });
  });

  it("resizes a nested table member's declared grid", () => {
    const child: SlideChild = {
      group: {
        x: 0,
        y: 0,
        width: 200 * 9525,
        height: 200 * 9525,
        childOffsetX: 0,
        childOffsetY: 0,
        childExtentWidth: 200 * 9525,
        childExtentHeight: 200 * 9525,
        children: [
          {
            table: {
              x: 0,
              y: 0,
              width: 100 * 9525,
              height: 100 * 9525,
              columnWidths: [50 * 9525, 50 * 9525],
              rows: [
                { height: 50 * 9525, cells: [{ text: "a" }, { text: "b" }] },
                { height: 50 * 9525, cells: [{ text: "c" }, { text: "d" }] },
              ],
            },
          },
        ],
      },
    };
    resizeMemberByPath(child, [0], { x: 0, y: 0, width: 200, height: 200 });
    const table = groupChildOf(child, 0);
    if (!("table" in table)) throw new Error("expected a table member");
    expect(table.table.columnWidths).toEqual([100 * 9525, 100 * 9525]);
    expect(table.table.rows.map((row) => row.height)).toEqual([100 * 9525, 100 * 9525]);
  });

  it("folds a group's rotation into each flattened member", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              group: {
                x: 0,
                y: 0,
                width: 1905000,
                height: 952500,
                childOffsetX: 0,
                childOffsetY: 0,
                childExtentWidth: 1905000,
                childExtentHeight: 952500,
                rotation: 90,
                children: [
                  {
                    shape: {
                      x: 0,
                      y: 0,
                      width: 952500,
                      height: 952500,
                      properties: { geometry: "rect", fill: "FF0000" },
                    },
                  },
                ],
              },
            },
          ],
        },
      ],
    });
    const [member] = slides[0]!.members;
    expect(member).toMatchObject({
      x: 50,
      y: -50,
      width: 100,
      height: 100,
      rotation: 90,
    });
  });

  it("hits, moves and resizes a member inside a rotated group", () => {
    const child: SlideChild = {
      group: {
        x: 1905000,
        y: 952500,
        width: 1905000,
        height: 952500,
        childOffsetX: 0,
        childOffsetY: 0,
        childExtentWidth: 1905000,
        childExtentHeight: 952500,
        rotation: 90,
        children: [
          {
            shape: {
              x: 476250,
              y: 238125,
              width: 952500,
              height: 476250,
              properties: { geometry: "rect" },
            },
          },
        ],
      },
    };
    const hit = memberAt(child, 300, 150);
    expect(hit).toMatchObject({
      path: [0],
      x: 250,
      y: 125,
      width: 100,
      height: 50,
      rotation: 90,
      groupRotation: 90,
    });
    expect(memberByPath(child, [0])).toEqual(hit);

    offsetMemberByPath(child, [0], 10, 20);
    const moved = groupChildOf(child, 0);
    if (!("shape" in moved)) throw new Error("expected a shape member");
    expect(moved.shape).toMatchObject({
      x: 70 * 9525,
      y: 15 * 9525,
    });

    resizeMemberByPath(child, [0], { x: 260, y: 145, width: 100, height: 50 });
    const resized = groupChildOf(child, 0);
    if (!("shape" in resized)) throw new Error("expected a shape member");
    expect(resized.shape).toMatchObject({
      x: 70 * 9525,
      y: 15 * 9525,
      width: 100 * 9525,
      height: 50 * 9525,
    });
  });
});

describe("shape fills", () => {
  it("projects a gradient fill as renderer-native stops", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 952500,
                height: 952500,
                properties: {
                  geometry: "rect",
                  fill: {
                    type: "gradient",
                    angle: 90,
                    stops: [
                      { position: 0, color: "FF0000" },
                      { position: 100, color: "FFFFFF" },
                    ],
                  },
                },
              },
            },
          ],
        },
      ],
    } as never);
    expect(slides[0]!.members[0]).toMatchObject({
      kind: "shape",
      fill: {
        type: "linear",
        from: { x: 50, y: 0 },
        to: { x: 50, y: 100 },
        stops: [
          { offset: 0, color: "#FF0000" },
          { offset: 1, color: "#FFFFFF" },
        ],
      },
    });
  });

  it("projects a theme-colored pattern fill as a tiled image", () => {
    const { slides } = project({
      masters: [{ theme: { colorScheme: { accent1: "FF0000" } } }] as never,
      slides: [
        {
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 952500,
                height: 952500,
                properties: {
                  geometry: "rect",
                  fill: {
                    type: "pattern",
                    pattern: "cross",
                    foregroundColor: { value: "accent1" },
                    backgroundColor: "FFFFFF",
                  },
                },
              },
            },
          ],
        },
      ],
    } as never);
    const member = slides[0]!.members[0]!;
    if (member.kind !== "shape") throw new Error("expected a shape");
    const fill = member.fill;
    if (typeof fill !== "object" || fill.type !== "image")
      throw new Error("expected a pattern paint");
    expect(fill).toMatchObject({ type: "image", mode: "repeat", repeat: true });
    const svg = decodeURIComponent(fill.url.split(",")[1]!);
    expect(svg).toContain('fill="#FF0000"');
    expect(svg).toContain('fill="#FFFFFF"');
    expect(svg).toContain('d="M0 .5H8 M.5 0V8"');
  });

  it("reads an outer shadow from the structured effect DAG", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 952500,
                height: 952500,
                properties: {
                  geometry: "rect",
                  effectDag: {
                    outerShadow: {
                      distance: 50800,
                      direction: 45,
                      color: { value: "000000", transforms: { alpha: 40 } },
                    },
                  },
                },
              },
            },
          ],
        },
      ],
    } as never);
    const member = slides[0]!.members[0]!;
    if (member.kind !== "shape") throw new Error("expected a shape");
    expect(member.shadow).toMatchObject({ blur: 0, opacity: 0.4 });
    expect(member.shadow?.color).toBe("000000");
  });

  it("carries color alpha through shape and background paints", () => {
    const { slides } = project({
      masters: [{ theme: { colorScheme: { accent1: "FF0000" } } }] as never,
      slides: [
        {
          background: {
            fill: { type: "solid", color: { value: "FF0000", transforms: { alpha: 25 } } },
          },
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 952500,
                height: 952500,
                properties: {
                  geometry: "rect",
                  fill: {
                    type: "pattern",
                    pattern: "cross",
                    foregroundColor: { value: "accent1", transforms: { alpha: 50 } },
                    backgroundColor: "FFFFFF",
                  },
                },
              },
            },
          ],
        },
        {
          background: {
            fill: {
              type: "gradient",
              angle: 90,
              stops: [
                { position: 0, color: { value: "FF0000", transforms: { alpha: 75 } } },
                { position: 1, color: "FFFFFF" },
              ],
            },
          },
        },
      ],
    } as never);
    expect(slides[0]!.background).toEqual({
      kind: "solid",
      color: "rgba(255, 0, 0, 0.25)",
    });
    const member = slides[0]!.members[0]!;
    if (member.kind !== "shape" || typeof member.fill !== "object" || member.fill.type !== "image")
      throw new Error("expected a pattern paint");
    const svg = decodeURIComponent(member.fill.url.split(",")[1]!);
    expect(svg).toContain('fill="rgba(255, 0, 0, 0.5)"');
    expect(slides[1]!.background).toMatchObject({
      kind: "gradient",
      stops: [
        { color: "rgba(255, 0, 0, 0.75)", position: 0 },
        { color: "FFFFFF", position: 1 },
      ],
    });
  });
});

describe("pictures and background", () => {
  it("projects a parsed picture placeholder at its layout position without changing its crop", async () => {
    const bytes = await generatePresentation(
      {
        masters: [
          {
            name: "Deck",
            layouts: [
              {
                name: "Picture slide",
                children: [
                  {
                    shape: {
                      placeholder: "picture",
                      placeholderIndex: 2,
                      x: 0,
                      y: 0,
                      width: 9525,
                      height: 9525,
                    },
                  },
                  {
                    shape: {
                      placeholder: "picture",
                      placeholderIndex: 3,
                      x: 952500,
                      y: 1905000,
                      width: 3810000,
                      height: 1905000,
                    },
                  },
                ],
              },
            ],
          },
        ],
        slides: [
          {
            master: "Deck",
            layout: "Picture slide",
            children: [
              {
                picture: {
                  type: "png",
                  data: png,
                  placeholder: "picture",
                  placeholderIndex: 3,
                  sourceRectangle: { left: 25 },
                },
              },
            ],
          },
        ],
      },
      { type: "uint8array" },
    );
    const parsed = await parsePresentation(bytes);
    const { slides } = project(parsed);

    expect(slides[0]?.members).toMatchObject([
      {
        kind: "picture",
        x: 100,
        y: 200,
        width: 400,
        height: 200,
        src: pngSrc,
        crop: { left: 0.25 },
      },
    ]);
    const child = parsed.slides?.[0]?.children?.[0];
    expect(child).toMatchObject({ picture: { placeholderIndex: 3 } });
    expect(child).not.toHaveProperty("picture.width");
  });

  it("projects a picture with src, crop and flips", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              picture: {
                type: "png",
                data: png,
                x: 0,
                y: 0,
                width: 952500,
                height: 952500,
                flipHorizontal: true,
                sourceRectangle: { left: 10, right: 20 },
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members[0]).toMatchObject({
      kind: "picture",
      src: pngSrc,
      flipH: true,
      crop: { left: 0.1, top: 0, right: 0.2, bottom: 0 },
    });
  });

  it("projects SVG picture data with an image MIME type", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              picture: {
                type: "svg",
                data: '<svg xmlns="http://www.w3.org/2000/svg"/>',
                x: 0,
                y: 0,
                width: 952500,
                height: 952500,
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members[0]).toMatchObject({
      kind: "picture",
      src: expect.stringMatching(/^data:image\/svg\+xml;base64,/),
    });
  });

  it("projects blip tile transforms for shapes and backgrounds", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              picture: {
                type: "png",
                data: png,
                x: 0,
                y: 0,
                width: 952500,
                height: 952500,
              },
            },
            {
              shape: {
                x: 0,
                y: 0,
                width: 952500,
                height: 952500,
                properties: {
                  geometry: "rect",
                  fill: {
                    type: "blip",
                    data: png,
                    imageType: "png",
                    tile: {
                      tx: 9525,
                      ty: 19050,
                      sx: 50,
                      sy: 150,
                      alignment: "bottomRight",
                    },
                  },
                },
              },
            },
          ],
        },
        {
          background: {
            fill: {
              type: "blip",
              data: png,
              imageType: "png",
              tile: { sx: 25, alignment: "topRight" },
            },
          },
        },
      ],
    } as never);
    expect(slides[0]!.members[1]).toMatchObject({
      kind: "shape",
      fill: {
        type: "image",
        mode: "repeat",
        repeat: true,
        scale: { x: 0.5, y: 1.5 },
        offset: { x: 1, y: 2 },
        align: "bottom-right",
      },
    });
    expect(slides[1]!.background).toMatchObject({
      kind: "image",
      tile: { scale: { x: 0.25, y: 1 }, align: "top-right" },
    });
  });

  it("carries the slide's solid background", () => {
    const { slides } = project({
      slides: [{ background: { fill: { type: "solid", color: "0B57D0" } } }],
    });
    expect(slides[0]!.background).toEqual({ kind: "solid", color: "0B57D0" });
  });

  it("projects a linear gradient's stops and angle", () => {
    const { slides } = project({
      slides: [
        {
          background: {
            fill: {
              type: "gradient",
              angle: 90,
              stops: [
                { position: 0, color: "0B57D0" },
                { position: 1, color: "FFFFFF" },
              ],
            },
          },
        },
      ],
    });
    expect(slides[0]!.background).toEqual({
      kind: "gradient",
      angle: 90,
      stops: [
        { color: "0B57D0", position: 0 },
        { color: "FFFFFF", position: 1 },
      ],
    });
  });

  it("projects the gradient options form's path shade", () => {
    const { slides } = project({
      slides: [
        {
          background: {
            fill: {
              type: "gradient",
              options: {
                stops: [
                  { position: 0, color: { value: "112233" } },
                  { position: 1, color: { value: "FFFFFF" } },
                ],
                shade: { path: "circle" },
              },
            },
          },
        },
      ],
    });
    expect(slides[0]!.background).toMatchObject({ kind: "gradient", path: "circle" });
  });

  it("projects a picture background to a data URL", () => {
    const { slides } = project({
      slides: [{ background: { fill: { type: "blip", data: png, imageType: "png" } } }],
    } as never);
    expect(slides[0]!.background).toEqual({ kind: "image", src: pngSrc });
  });

  it("tiles a pattern fill's preset geometry and colors", () => {
    const { slides } = project({
      slides: [
        {
          background: {
            fill: {
              type: "pattern",
              pattern: "cross",
              foregroundColor: "FF0000",
              backgroundColor: "00FF00",
            },
          },
        },
      ],
    } as never);
    const background = slides[0]!.background;
    if (background?.kind !== "image") throw new Error("expected a pattern image");
    const svg = decodeURIComponent(background.src.split(",")[1]!);
    expect(svg).toContain('pattern id="pattern"');
    expect(svg).toContain('patternUnits="userSpaceOnUse"');
    expect(svg).toContain('fill="#FF0000"');
    expect(svg).toContain('fill="#00FF00"');
    expect(svg).toContain('d="M0 .5H8 M.5 0V8"');
  });

  it("resolves phClr and theme colors in a bgRef pattern", () => {
    const { slides } = project({
      masters: [
        {
          theme: {
            colorScheme: { dark1: "111111" },
            formatScheme: {
              backgroundFillStyles: [
                {
                  type: "pattern",
                  pattern: "diagonalCross",
                  foregroundColor: { value: "phClr" },
                  backgroundColor: { value: "tx1" },
                },
              ],
              fillStyles: [],
              lineStyles: [],
              effectStyles: [],
            },
          },
        },
      ] as never,
      slides: [{ background: { reference: { index: 1001, color: "AA0000" } } }],
    } as never);
    const background = slides[0]!.background;
    if (background?.kind !== "image") throw new Error("expected a pattern image");
    const svg = decodeURIComponent(background.src.split(",")[1]!);
    expect(svg).toContain('fill="#AA0000"');
    expect(svg).toContain('fill="#111111"');
  });

  it("resolves a bgRef through the theme's background fill styles", () => {
    const { slides } = project({
      masters: [
        {
          theme: {
            colorScheme: { light1: "F8F9FA", accent1: "0B57D0" },
            formatScheme: {
              backgroundFillStyles: [
                { type: "solid", color: { value: "phClr" } },
                {
                  type: "gradient",
                  shade: { angle: 90 },
                  stops: [
                    { position: 0, color: { value: "phClr" } },
                    { position: 1, color: { value: "accent1" } },
                  ],
                },
              ],
              fillStyles: [],
              lineStyles: [],
              effectStyles: [],
            },
          },
        },
      ] as never,
      slides: [{ background: { reference: { index: 1001, color: { value: "bg1" } } } }],
    });
    // 1001 → the first bg style; its phClr takes the reference's color, and
    // bg1 maps (through the default color map) to the theme's light1.
    expect(slides[0]!.background).toEqual({ kind: "solid", color: "F8F9FA" });
  });

  it("selects the theme fill list for inherited and explicit bgRef indices after parsing", async () => {
    const source: PresentationOptions = {
      masters: [
        {
          name: "Master",
          background: { reference: { index: 1001 } },
          layouts: [{ name: "Layout", type: "blank", background: { reference: { index: 1 } } }],
          theme: {
            formatScheme: {
              fillStyles: [{ type: "solid", color: "123456" }],
              backgroundFillStyles: [
                { type: "solid", color: "ABCDEF" },
                { type: "solid", color: "FF0000" },
              ],
              lineStyles: [],
              effectStyles: [],
            },
          },
        },
      ],
      slides: [
        { master: "Master", layout: "Layout" },
        ...[0, 1000, 1001].map((index) => ({
          master: "Master",
          layout: "Layout",
          background: { reference: { index } },
        })),
      ],
    };
    const bytes = await generatePresentation(source, { type: "uint8array" });
    const { slides } = project(await parsePresentation(bytes));
    expect(slides.map((slide) => slide.background)).toEqual([
      { kind: "solid", color: "123456" },
      undefined,
      undefined,
      { kind: "solid", color: "ABCDEF" },
    ]);
  });

  it("resolves the second bg style's gradient with phClr stops", () => {
    const { slides } = project({
      masters: [
        {
          theme: {
            colorScheme: { accent1: "112233", accent2: "EEDDCC" },
            formatScheme: {
              backgroundFillStyles: [
                { type: "solid", color: { value: "phClr" } },
                {
                  type: "gradient",
                  shade: { angle: 90 },
                  stops: [
                    { position: 0, color: { value: "phClr" } },
                    { position: 1, color: { value: "accent2" } },
                  ],
                },
              ],
              fillStyles: [],
              lineStyles: [],
              effectStyles: [],
            },
          },
        },
      ] as never,
      slides: [{ background: { reference: { index: 1002, color: { value: "accent1" } } } }],
    });
    expect(slides[0]!.background).toEqual({
      kind: "gradient",
      angle: 90,
      stops: [
        { color: "112233", position: 0 },
        { color: "EEDDCC", position: 1 },
      ],
    });
  });

  it("evaluates phClr transforms in a bgRef fill", () => {
    const { slides } = project({
      masters: [
        {
          theme: {
            colorScheme: { accent1: "FF0000" },
            formatScheme: {
              backgroundFillStyles: [
                {
                  type: "solid",
                  color: { value: "phClr", transforms: { lumMod: 20, lumOff: 80 } },
                },
              ],
              fillStyles: [],
              lineStyles: [],
              effectStyles: [],
            },
          },
        },
      ] as never,
      slides: [{ background: { reference: { index: 1001, color: { value: "accent1" } } } }],
    });
    expect(slides[0]!.background).toEqual({ kind: "solid", color: "FFCCCC" });
  });

  it("inherits the master's bgRef when the slide declares no background", () => {
    const { slides } = project({
      masters: [
        {
          background: { reference: { index: 1001, color: { value: "tx1" } } },
          theme: {
            colorScheme: { dark1: "1A1A1A" },
            formatScheme: {
              backgroundFillStyles: [{ type: "solid", color: { value: "phClr" } }],
              fillStyles: [],
              lineStyles: [],
              effectStyles: [],
            },
          },
        },
      ] as never,
      slides: [{}],
    });
    expect(slides[0]!.background).toEqual({ kind: "solid", color: "1A1A1A" });
  });

  it("drops cNvPr-hidden children from the projection", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 952500,
                height: 952500,
                name: "visible",
                properties: { geometry: "rect", fill: "FF0000" },
              },
            },
            {
              shape: {
                x: 952500,
                y: 0,
                width: 952500,
                height: 952500,
                name: "ghost",
                hidden: true,
                properties: { geometry: "rect", fill: "00FF00" },
              },
            },
            {
              table: {
                x: 0,
                y: 1905000,
                width: 1905000,
                height: 952500,
                columnWidths: [952500, 952500],
                rows: [
                  {
                    height: 952500,
                    cells: [{ text: "a" }, { text: "b" }],
                  },
                ],
              },
            },
          ],
        },
      ],
    });
    // The visible shape and the table paint; the hidden one drops out.
    expect(slides[0]!.members).toHaveLength(2);
    expect(slides[0]!.members.filter((m) => m.kind === "shape")).toHaveLength(1);
    expect(slides[0]!.members.filter((m) => m.kind === "table")).toHaveLength(1);
  });
});

describe("text bullet projection", () => {
  const bodyOf = (paragraphs: unknown[]) => ({ paragraphs }) as never;

  it("prepends a synthetic bullet glyph with PowerPoint's hanging indent", () => {
    const blocks = textBlocks(
      bodyOf([{ properties: { bullet: { type: "char" } }, children: ["first"] }]),
    );
    const marker = blocks[0]!.inline[0]! as { text: string; synthetic?: boolean };
    const hop = blocks[0]!.inline[1]! as { kind: string };
    expect(marker).toMatchObject({ text: "•", synthetic: true });
    expect(hop).toMatchObject({ kind: "tab" });
    expect(blocks[0]!.indent).toEqual({
      leftPx: 342900 / EMU_PER_PX,
      firstLinePx: -342900 / EMU_PER_PX,
    });
  });

  it("numbers consecutive autoNum paragraphs and restarts after plain text", () => {
    const blocks = textBlocks(
      bodyOf([
        { properties: { bullet: { type: "autoNum" } }, children: ["a"] },
        { properties: { bullet: { type: "autoNum", format: "alphaLcPeriod" } }, children: ["b"] },
        { children: ["plain"] },
        { properties: { bullet: { type: "autoNum" } }, children: ["c"] },
      ]),
    );
    const textOf = (block: (typeof blocks)[number]) => (block.inline[0] as { text?: string }).text;
    expect(textOf(blocks[0]!)).toBe("1.");
    expect(textOf(blocks[1]!)).toBe("a.");
    // The plain paragraph broke the series — the next list restarts at one.
    expect(textOf(blocks[3]!)).toBe("1.");
  });

  it("restarts numbering after an explicit buNone paragraph", () => {
    const blocks = textBlocks(
      bodyOf([
        { properties: { bullet: { type: "autoNum" } }, children: ["a"] },
        { properties: { bullet: { type: "none" } }, children: ["plain"] },
        { properties: { bullet: { type: "autoNum" } }, children: ["b"] },
      ]),
    );
    expect((blocks[0]!.inline[0] as { text?: string }).text).toBe("1.");
    expect((blocks[2]!.inline[0] as { text?: string }).text).toBe("1.");
  });

  it("lands indentLevel on a deeper marL", () => {
    const blocks = textBlocks(
      bodyOf([{ properties: { bullet: { type: "char" }, indentLevel: 1 }, children: ["x"] }]),
    );
    expect(blocks[0]!.indent).toEqual({
      leftPx: (342900 + 457200) / EMU_PER_PX,
      firstLinePx: -(342900 + 457200) / EMU_PER_PX,
    });
  });

  it("resolves picture bullets from their owning slide relationship", () => {
    const { slides } = project({
      rawParts: [{ path: "ppt/media/bullet.png", data: png }],
      passthroughRelationships: [
        {
          source: "ppt/slides/slide1.xml",
          rId: "rIdBullet",
          relationshipType:
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
          target: "../media/bullet.png",
        },
      ],
      slides: [
        {
          sourcePath: "ppt/slides/slide1.xml",
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 1905000,
                height: 952500,
                textBody: {
                  paragraphs: [
                    {
                      properties: { bullet: { type: "picture", embed: "rIdBullet" } },
                      text: "item",
                    },
                  ],
                },
              },
            },
          ],
        },
      ],
    });
    const member = slides[0]!.members[0]!;
    if (member.kind !== "textBox") throw new Error("expected a text box member");
    const block = member.blocks[0];
    if (block?.kind !== "paragraph") throw new Error("expected a paragraph block");
    expect(block.inline[0]).toMatchObject({
      kind: "picture",
      widthPx: ptToPx(12.6),
      heightPx: ptToPx(12.6),
      src: pngSrc,
    });
  });

  it("keeps a picture bullet's source aspect and line height", () => {
    const { slides } = project({
      rawParts: [{ path: "ppt/media/bullet.png", data: widePng }],
      passthroughRelationships: [
        {
          source: "ppt/slides/slide1.xml",
          rId: "rIdBullet",
          relationshipType:
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
          target: "../media/bullet.png",
        },
      ],
      slides: [
        {
          sourcePath: "ppt/slides/slide1.xml",
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 1905000,
                height: 952500,
                textBody: {
                  paragraphs: [
                    {
                      properties: { bullet: { type: "picture", embed: "rIdBullet" } },
                      text: "item",
                    },
                  ],
                },
              },
            },
          ],
        },
      ],
    });
    const member = slides[0]!.members[0]!;
    if (member.kind !== "textBox") throw new Error("expected a text box member");
    const block = member.blocks[0];
    if (block?.kind !== "paragraph") throw new Error("expected a paragraph block");
    expect(block.inline[0]).toMatchObject({
      kind: "picture",
      widthPx: ptToPx(12.6) * 2,
      heightPx: ptToPx(12.6),
      marker: true,
      src: widePngSrc,
    });
  });

  it("scopes an image rId to the layout or slide that owns it", () => {
    const { slides } = project({
      rawParts: [
        { path: "ppt/media/layout.png", data: widePng },
        { path: "ppt/media/slide.png", data: png },
      ],
      passthroughRelationships: [
        {
          source: "ppt/slideLayouts/slideLayout1.xml",
          rId: "rIdBullet",
          relationshipType:
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
          target: "../media/layout.png",
        },
        {
          source: "ppt/slides/slide1.xml",
          rId: "rIdBullet",
          relationshipType:
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
          target: "../media/slide.png",
        },
      ],
      masters: [
        {
          name: "Master",
          sourcePath: "ppt/slideMasters/slideMaster1.xml",
          layouts: [
            {
              layoutId: 1,
              sourcePath: "ppt/slideLayouts/slideLayout1.xml",
              children: [
                {
                  shape: {
                    x: 0,
                    y: 0,
                    width: 1905000,
                    height: 952500,
                    textBody: {
                      paragraphs: [
                        {
                          properties: { bullet: { type: "picture", embed: "rIdBullet" } },
                          text: "layout",
                        },
                      ],
                    },
                  },
                },
              ],
            },
          ],
        },
      ],
      slides: [
        {
          master: "Master",
          layoutKey: "layout:1",
          sourcePath: "ppt/slides/slide1.xml",
          children: [
            {
              shape: {
                x: 0,
                y: 0,
                width: 1905000,
                height: 952500,
                textBody: {
                  paragraphs: [
                    {
                      properties: { bullet: { type: "picture", embed: "rIdBullet" } },
                      text: "slide",
                    },
                  ],
                },
              },
            },
          ],
        },
      ],
    });
    const inherited = slides[0]!.members[0]!;
    const owned = slides[0]!.members[1]!;
    expect(inherited.kind).toBe("textBox");
    expect(owned.kind).toBe("textBox");
    expect(
      inherited.kind === "textBox" &&
        inherited.blocks[0]?.kind === "paragraph" &&
        inherited.blocks[0].inline[0],
    ).toMatchObject({ src: widePngSrc });
    expect(
      owned.kind === "textBox" &&
        owned.blocks[0]?.kind === "paragraph" &&
        owned.blocks[0].inline[0],
    ).toMatchObject({ src: pngSrc });
  });

  it("omits a picture bullet when its relationship is unavailable", () => {
    const blocks = textBlocks(
      bodyOf([
        {
          properties: { bullet: { type: "picture", embed: "missing" } },
          children: ["item"],
        },
      ]),
    );
    expect(blocks[0]!.inline).toEqual([{ kind: "text", text: "item", style: expect.any(Object) }]);
  });

  it("projects line spacing as an exact or multiple line height", () => {
    const blocks = textBlocks(
      bodyOf([
        { properties: { lineSpacingPercent: 150 }, children: ["a"] },
        { properties: { lineSpacingPoints: 24 }, children: ["b"] },
      ]),
    );
    expect(blocks[0]!.spacing?.lineHeight).toEqual({ rule: "exact", px: 43.2 });
    expect(blocks[1]!.spacing?.lineHeight).toEqual({ rule: "exact", px: 32 });
  });

  it("applies spaceBefore between paragraphs but not before the first", () => {
    const blocks = textBlocks(
      bodyOf([
        { properties: { spaceAfter: 13.52, spaceBefore: 35.04 }, children: ["a"] },
        { properties: { spaceBefore: 6.41 }, children: ["b"] },
      ]),
    );
    expect(blocks[0]!.spacing?.beforePx).toBe(0);
    expect(blocks[1]!.spacing?.beforePx).toBeCloseTo(ptToPx(13.52 + 6.41));
  });

  it("projects baseline percentages as superscript and subscript", () => {
    const blocks = textBlocks(
      bodyOf([
        { children: [{ text: "normal", baseline: 0 }] },
        { children: [{ text: "st", baseline: 30 }] },
        { children: [{ text: "nd", baseline: -25 }] },
      ]),
    );
    expect(blocks[0]!.inline[0]).not.toHaveProperty("style.verticalAlign");
    expect(blocks[1]!.inline[0]).toMatchObject({ style: { verticalAlign: "superscript" } });
    expect(blocks[2]!.inline[0]).toMatchObject({ style: { verticalAlign: "subscript" } });
  });
});

describe("theme font projection", () => {
  it("uses the theme minor latin face when a run has no font", () => {
    const blocks = textBlocks(
      { paragraphs: [{ children: [{ text: "标题" }] }] },
      { themeFonts: { minor: { latin: "Aptos" } } },
    );
    expect(blocks[0]!.inline[0]).toMatchObject({ style: { family: "Aptos" } });
  });

  it("resolves string theme font references through the owning master", () => {
    const blocks = textBlocks(
      { paragraphs: [{ children: [{ text: "表头", font: "+mn-ea" }] }] },
      { themeFonts: { minor: { eastAsian: "Microsoft YaHei" } } },
    );
    expect(blocks[0]!.inline[0]).toMatchObject({
      style: { family: "Microsoft YaHei" },
    });
  });
});

describe("media frame projection", () => {
  it("wraps the poster in a browser URL and preserves the media family", () => {
    const video: SlideChild = {
      video: {
        x: 0,
        y: 0,
        width: 1905000,
        height: 952500,
        data: new Uint8Array([1, 2, 3]),
        type: "mp4",
        poster: new Uint8Array([1, 2, 3]),
        posterType: "png",
        fileName: "clip.mp4",
      },
    } as unknown as SlideChild;
    const { slides } = project({ slides: [{ children: [video] }] });
    expect(slides[0]!.members[0]).toMatchObject({
      kind: "mediaFrame",
      media: "video",
      width: 200,
      height: 100,
      src: "data:image/png;base64,AQID",
      fileName: "clip.mp4",
    });
  });

  it("projects frame flips and rotation onto the media member", () => {
    const video: SlideChild = {
      video: {
        x: 0,
        y: 0,
        width: 1905000,
        height: 952500,
        type: "mp4",
        flipHorizontal: true,
        flipVertical: true,
        rotation: 30,
      },
    } as unknown as SlideChild;
    const { slides } = project({ slides: [{ children: [video] }] });
    expect(slides[0]!.members[0]).toMatchObject({ flipH: true, flipV: true, rotation: 30 });
  });

  it("projects BMP posters through the shared picture decoder mapping", () => {
    const video: SlideChild = {
      video: {
        x: 0,
        y: 0,
        width: 1905000,
        height: 952500,
        type: "mp4",
        poster: new Uint8Array([1, 2, 3]),
        posterType: "bmp",
      },
    } as unknown as SlideChild;
    const { slides } = project({ slides: [{ children: [video] }] });

    expect(slides[0]!.members[0]).toMatchObject({
      kind: "mediaFrame",
      src: "data:image/bmp;base64,AQID",
    });
  });

  it("carries the playable data URL for the browser-decodable formats", () => {
    const video: SlideChild = {
      video: {
        x: 0,
        y: 0,
        width: 1905000,
        height: 952500,
        data: new Uint8Array([1, 2, 3]),
        type: "mp4",
      },
    } as unknown as SlideChild;
    const { slides } = project({ slides: [{ children: [video] }] });
    expect(slides[0]!.members[0]).toMatchObject({
      playable: { src: "data:video/mp4;base64,AQID", mime: "video/mp4" },
    });
  });

  it("projects poster crops and player settings onto the media member", () => {
    const video: SlideChild = {
      video: {
        x: 0,
        y: 0,
        width: 1905000,
        height: 952500,
        data: new Uint8Array([1, 2, 3]),
        type: "mp4",
        poster: new Uint8Array([1, 2, 3]),
        posterType: "png",
        sourceRectangle: { left: 10, top: 20, right: 30, bottom: 40 },
        trim: { start: 2, end: 8 },
        playback: { loop: true, mute: true, volume: -6, zoom: "fit" },
      },
    } as unknown as SlideChild;
    const { slides } = project({ slides: [{ children: [video] }] });
    expect(slides[0]!.members[0]).toMatchObject({
      crop: { left: 0.1, top: 0.2, right: 0.3, bottom: 0.4 },
      playback: { loop: true, muted: true, volume: 10 ** (-6 / 20), trim: { start: 2, end: 8 } },
    });
  });

  it("keeps the exotic containers unplayable", () => {
    const video: SlideChild = {
      video: {
        x: 0,
        y: 0,
        width: 1905000,
        height: 952500,
        data: new Uint8Array([1, 2, 3]),
        type: "wmv",
      },
    } as unknown as SlideChild;
    const { slides } = project({ slides: [{ children: [video] }] });
    expect(slides[0]!.members[0]).not.toHaveProperty("playable");
  });

  it("gives audio without a poster the stable dark-player payload", () => {
    const audio: SlideChild = {
      audio: {
        x: 0,
        y: 0,
        width: 1905000,
        height: 476250,
        type: "mp3",
        fileName: "voice.mp3",
      },
    } as unknown as SlideChild;
    const { slides } = project({ slides: [{ children: [audio] }] });
    expect(slides[0]!.members[0]).toMatchObject({
      kind: "mediaFrame",
      media: "audio",
      height: 50,
      fileName: "voice.mp3",
    });
    expect(slides[0]!.members[0]).not.toHaveProperty("src");
  });
});

describe("smartart fallback projection", () => {
  const smartart: SlideChild = {
    smartart: {
      x: 0,
      y: 0,
      width: 4762500,
      height: 1905000,
      layout: "process1",
      nodes: [{ text: "Start" }, { text: "Middle" }, { text: "End" }],
    },
  } as unknown as SlideChild;

  it("projects the diagram family and node tree", () => {
    const { slides } = project({ slides: [{ children: [smartart] }] });
    expect(slides[0]!.members).toHaveLength(1);
    expect(slides[0]!.members[0]).toMatchObject({
      kind: "smartArt",
      width: 500,
      height: 200,
      layout: "process1",
      nodes: [{ text: "Start" }, { text: "Middle" }, { text: "End" }],
    });
  });

  it("addresses nested diagram members through their group path", () => {
    const child: SlideChild = {
      group: {
        x: 0,
        y: 0,
        width: 9525000,
        height: 1905000,
        childOffsetX: 0,
        childOffsetY: 0,
        childExtentWidth: 4762500,
        childExtentHeight: 1905000,
        children: [smartart],
      },
    };
    const hit = memberAt(child, 600, 100);
    expect(hit).toMatchObject({ path: [0], x: 0, y: 0, width: 1000, height: 200 });
  });
});
describe("live field projection", () => {
  const fieldBody = (type: string, cached: string) =>
    ({ paragraphs: [{ children: [{ type, text: cached }] }] }) as never;

  it("evaluates slide numbers per projected slide", () => {
    const shape = (number: string): SlideChild =>
      ({
        shape: {
          x: 0,
          y: 0,
          width: 952500,
          height: 952500,
          textBody: {
            paragraphs: [{ children: [{ type: "slidenum", text: number }] }],
          },
        },
      }) as never;
    const { slides } = project({
      slides: [{ children: [shape("7")] }, { children: [shape("7")] }],
    });
    const textOf = (index: number) => {
      const box = slides[index]!.members[0]!;
      if (box.kind !== "textBox") throw new Error("expected a text box");
      const paragraph = box.blocks[0];
      if (paragraph?.kind !== "paragraph") throw new Error("expected a paragraph");
      return paragraph.inline[0]!;
    };
    expect(textOf(0)).toMatchObject({ text: "1" });
    expect(textOf(1)).toMatchObject({ text: "2" });
  });

  it("starts live slide numbers at the presentation's first slide number", () => {
    const shape: SlideChild = {
      shape: {
        x: 0,
        y: 0,
        width: 952500,
        height: 952500,
        textBody: { paragraphs: [{ children: [{ type: "slidenum", text: "7" }] }] },
      },
    } as never;
    const { slides } = project({ firstSlideNum: 5, slides: [{ children: [shape] }] });
    const box = slides[0]!.members[0]!;
    if (box.kind !== "textBox") throw new Error("expected a text box");
    const paragraph = box.blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected a paragraph");
    expect(paragraph.inline[0]).toMatchObject({ text: "5" });
  });

  it("formats the current date and keeps unknown field caches", () => {
    const date = textBlocks(fieldBody("datetimeFigureOut", "cached"), {
      now: new Date(2026, 8, 27),
    })[0]!.inline[0]!;
    const unknown = textBlocks(fieldBody("custom", "cached"))[0]!.inline[0]!;
    expect(date).toMatchObject({ text: "9/27/2026" });
    expect(unknown).toMatchObject({ text: "cached" });
  });
});

describe("table style projection", () => {
  it("round-trips a real OLE object through package bytes", async () => {
    const source: PresentationOptions = {
      slides: [
        {
          children: [
            {
              ole: {
                x: 0,
                y: 0,
                width: 914400,
                height: 914400,
                name: "Report.xlsx",
                progId: "Excel.Sheet.12",
                showAsIcon: true,
                embed: { data: new Uint8Array([1, 2, 3]) },
                iconImage: { data: pngSrc, type: "png" },
              },
            },
          ],
        },
      ],
    };
    const bytes = await generatePresentation(source, { type: "uint8array" });
    const parsed = await parsePresentation(bytes);
    const child = parsed.slides?.[0]?.children?.[0];
    if (!child || !("ole" in child)) throw new Error("OLE child was lost");
    expect(child.ole.name).toBe("Report.xlsx");
    expect(child.ole.progId).toBe("Excel.Sheet.12");
    expect(new Uint8Array(child.ole.embed?.data as ArrayBufferLike)).toEqual(
      new Uint8Array([1, 2, 3]),
    );
    expect(child.ole.iconImage?.type).toBe("png");
  });

  it("projects an OLE object's required icon as its paint surface", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              ole: {
                x: 0,
                y: 0,
                width: 914400,
                height: 914400,
                name: "Report.xlsx",
                showAsIcon: true,
                embed: { data: png },
                iconImage: { data: pngSrc, type: "png" },
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members).toEqual([
      { kind: "picture", x: 0, y: 0, width: 96, height: 96, src: pngSrc, sourceChildIndex: 0 },
    ]);
  });

  it("keeps an OLE frame visible when it has no icon image", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              ole: {
                x: 914400,
                y: 457200,
                width: 1828800,
                height: 914400,
                name: "Report.xlsx",
                embed: { data: png },
              },
            },
          ],
        },
      ],
    });

    expect(slides[0]!.members).toEqual([
      {
        kind: "shape",
        x: 96,
        y: 48,
        width: 192,
        height: 96,
        fill: "F2F2F2",
        line: { px: 1, color: "808080" },
        sourceChildIndex: 0,
      },
    ]);
  });

  it("keeps an OLE frame visible when its icon format is not browser-decodable", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              ole: {
                x: 914400,
                y: 457200,
                width: 1828800,
                height: 914400,
                embed: { data: png },
                iconImage: { data: png, type: "emf" },
              },
            },
          ],
        },
      ],
    });

    expect(slides[0]!.members).toEqual([
      expect.objectContaining({
        kind: "shape",
        x: 96,
        y: 48,
        width: 192,
        height: 96,
        fill: "F2F2F2",
        line: { px: 1, color: "808080" },
        sourceChildIndex: 0,
      }),
    ]);
  });

  it("projects an OLE icon's outline", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              ole: {
                x: 0,
                y: 0,
                width: 914400,
                height: 914400,
                embed: { data: png },
                iconImage: {
                  data: pngSrc,
                  type: "png",
                  outline: { color: "FF0000", width: 19050 },
                },
              },
            },
          ],
        },
      ],
    });

    expect(slides[0]!.members[0]).toMatchObject({
      kind: "picture",
      line: { color: "FF0000", px: 2 },
    });
  });

  it("drops a hidden OLE object", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            {
              ole: {
                x: 0,
                y: 0,
                width: 914400,
                height: 914400,
                hidden: true,
                embed: { data: png },
                iconImage: { data: pngSrc, type: "png" },
              },
            },
          ],
        },
      ],
    });
    expect(slides[0]!.members).toEqual([]);
  });

  const tableChild = (table: Record<string, unknown>): SlideChild => ({ table }) as never;
  const tableOf = (pres: PresentationOptions) => {
    const { slides } = project(pres);
    const member = slides[0]!.members[0]!;
    if (member.kind !== "table") throw new Error("expected a table member");
    return member.table as {
      rows: {
        cells: {
          fill?: string;
          borders?: Record<string, unknown>;
          blocks: { kind: string; inline?: { kind: string; style?: unknown }[] }[];
        }[];
      }[];
    };
  };
  const inlineStyleOf = (cell: {
    blocks: { kind: string; inline?: { kind: string; style?: unknown }[] }[];
  }) => {
    const block = cell.blocks[0]!;
    if (block.kind !== "paragraph" || !block.inline) throw new Error("expected a paragraph");
    return block.inline[0]!.style;
  };
  const grid = {
    x: 0,
    y: 0,
    width: 1905000,
    height: 2857500,
    columnWidths: [952500, 952500],
    rows: [
      { height: 952500, cells: [{ text: "h1" }, { text: "h2" }] },
      { height: 952500, cells: [{ text: "a" }, { text: "b" }] },
      { height: 952500, cells: [{ text: "c" }, { text: "d" }] },
    ],
  };

  it("sizes auto rows from cell text when browser canvas is available", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            tableChild({
              ...grid,
              rows: [
                { height: 0, cells: [{ text: "a" }, { text: "b" }] },
                { height: 0, cells: [{ text: "c" }, { text: "d" }] },
              ],
            }),
          ],
        },
      ],
    });
    const member = slides[0]!.members[0]!;
    if (member.kind !== "table") throw new Error("expected a table member");
    const table = member.table as { rows: { heightPx: number }[] };
    expect(table.rows.every((row) => row.heightPx > 0)).toBe(true);
  });

  it("splits the frame over the walked grid when declared columns mismatch", () => {
    const { slides } = project({
      slides: [
        {
          children: [
            tableChild({
              ...grid,
              columnWidths: [952500],
              rows: [
                {
                  height: 952500,
                  cells: [{ text: "wide", columnSpan: 2 }, { text: "right" }],
                },
              ],
            }),
          ],
        },
      ],
    });
    const member = slides[0]!.members[0]!;
    if (member.kind !== "table") throw new Error("expected a table member");
    const table = member.table as { columnWidthsPx: number[] };
    expect(table.columnWidthsPx).toHaveLength(3);
    expect(table.columnWidthsPx[0]).toBeCloseTo(200 / 3, 7);
    expect(table.columnWidthsPx[1]).toBeCloseTo(200 / 3, 7);
    expect(table.columnWidthsPx[2]).toBeCloseTo(200 / 3, 7);
  });

  it("renders an unstyled table as PowerPoint's plain grid", () => {
    const table = tableOf({
      masters: [{ theme: { colorScheme: { accent1: "FF0000" } } }] as never,
      slides: [{ children: [tableChild({ ...grid, firstRow: true, bandRow: true })] }],
    });
    const [header, band1, band2] = table.rows.map((row) => row.cells);
    expect(header![0]).toMatchObject({ borders: { top: { color: "000000" } } });
    expect(header![0]!.fill).toBeUndefined();
    expect(inlineStyleOf(header![0]!)).toEqual({ family: "Calibri", sizePx: 24 });
    expect(band1![0]!.fill).toBeUndefined();
    expect(band2![0]!.fill).toBeUndefined();
  });

  it("applies a derived Medium Style 2 GUID to its replacement accent", () => {
    const table = tableOf({
      masters: [{ theme: { colorScheme: { accent1: "FF0000", accent2: "00FF00" } } }] as never,
      slides: [
        {
          children: [
            tableChild({
              ...grid,
              tableStyleId: "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}",
              firstRow: true,
              bandRow: true,
            }),
          ],
        },
      ],
    });
    const [header, band1, band2] = table.rows.map((row) => row.cells);
    expect(header![0]).toMatchObject({ fill: "00FF00" });
    expect(band1![0]).toMatchObject({ fill: "66FF66" });
    expect(band2![0]).toMatchObject({ fill: "33FF33" });
  });

  it("resolves Light Style 1 and Dark Style 1 accent variants", () => {
    const theme = { colorScheme: { accent2: "00AA00", accent3: "0000AA" } };
    const light = tableOf({
      masters: [{ theme }] as never,
      slides: [
        {
          children: [
            tableChild({
              ...grid,
              tableStyleId: "{0E3FDE45-AF77-4B5C-9715-49D594BDF05E}",
              firstRow: true,
            }),
          ],
        },
      ],
    });
    expect(light.rows[0]!.cells[0]!.fill).toBeUndefined();
    expect(light.rows[0]!.cells[0]!.borders).toMatchObject({ top: { color: "00AA00" } });

    const dark = tableOf({
      masters: [{ theme }] as never,
      slides: [
        {
          children: [
            tableChild({
              ...grid,
              tableStyleId: "{D03447BB-5D67-496B-8E87-E561075AD55C}",
              firstRow: true,
            }),
          ],
        },
      ],
    });
    expect(dark.rows[0]!.cells[0]).toMatchObject({ fill: "0000AA" });
    expect(dark.rows[1]!.cells[0]).toMatchObject({ fill: "3333BB" });
    expect(inlineStyleOf(dark.rows[0]!.cells[0]!)).toMatchObject({ bold: true, color: "FFFFFF" });
  });

  it("keeps Dark Style 2's two-accent derivation split by region", () => {
    const table = tableOf({
      masters: [{ theme: { colorScheme: { accent1: "FF0000", accent2: "00FF00" } } }] as never,
      slides: [
        {
          children: [
            tableChild({
              ...grid,
              tableStyleId: "{0660B408-B3CF-4A94-85FC-2B1E0A45F4A2}",
              firstRow: true,
              bandRow: true,
            }),
          ],
        },
      ],
    });
    const [header, band1, band2] = table.rows.map((row) => row.cells);
    expect(header![0]).toMatchObject({ fill: "00FF00" });
    expect(band1![0]).toMatchObject({ fill: "FF6666" });
    expect(band2![0]).toMatchObject({ fill: "FF3333" });
  });

  it("keeps the no-style GUID bare but honors explicit cell fills", () => {
    const table = tableOf({
      slides: [
        {
          children: [
            tableChild({
              ...grid,
              tableStyleId: "{2D5ABB26-0587-4C30-8999-92F81FD0307C}",
              firstRow: true,
              bandRow: true,
              rows: [
                {
                  height: 952500,
                  cells: [{ text: "h", fill: { type: "solid", color: "00FF00" } }, { text: "h2" }],
                },
                { height: 952500, cells: [{ text: "a" }, { text: "b" }] },
              ],
            }),
          ],
        },
      ],
    });
    const [header, body] = table.rows.map((row) => row.cells);
    expect(header![0]).toMatchObject({ fill: "00FF00" });
    expect(body![0]!.fill).toBeUndefined();
    expect(body![0]!.borders).toBeUndefined();
  });

  it("projects cell diagonal borders for the frame painter", () => {
    const table = tableOf({
      slides: [
        {
          children: [
            tableChild({
              ...grid,
              rows: [
                {
                  height: 952500,
                  cells: [
                    {
                      text: "diagonal",
                      borders: {
                        diagonalTopLeftToBottomRight: { width: 12700, color: "FF0000" },
                        diagonalBottomLeftToTopRight: { width: 19050, color: "00AA00" },
                      },
                    },
                    { text: "plain" },
                  ],
                },
              ],
            }),
          ],
        },
      ],
    });
    expect(table.rows[0]!.cells[0]!.borders).toMatchObject({
      diagonalTopLeftToBottomRight: { px: 4 / 3, color: "FF0000" },
      diagonalBottomLeftToTopRight: { px: 2, color: "00AA00" },
    });
    expect(Object.keys(table.rows[0]!.cells[1]!.borders ?? {})).toEqual([
      "top",
      "right",
      "bottom",
      "left",
    ]);
  });

  it("resolves a tblStyleLst entry by GUID and layers the flags", () => {
    const guid = "{11111111-2222-3333-4444-555555555555}";
    const table = tableOf({
      tableStyles: {
        defaultStyleId: guid,
        styles: [
          {
            styleId: guid,
            styleName: "Custom",
            regions: {
              wholeTbl: { cell: { fill: '<a:srgbClr val="EEEEEE"/>' } },
              firstRow: { cell: { fill: '<a:srgbClr val="222222"/>' } },
            },
          },
        ],
      },
      slides: [{ children: [tableChild({ ...grid, tableStyleId: guid, firstRow: true })] }],
    });
    const [header, body] = table.rows.map((row) => row.cells);
    expect(header![0]).toMatchObject({ fill: "222222" });
    expect(body![0]).toMatchObject({ fill: "EEEEEE" });
  });

  it("lets an explicit noFill cell override a styled fill", () => {
    const guid = "{11111111-2222-3333-4444-555555555555}";
    const table = tableOf({
      tableStyles: {
        defaultStyleId: guid,
        styles: [
          {
            styleId: guid,
            styleName: "Custom",
            regions: { wholeTbl: { cell: { fill: '<a:srgbClr val="EEEEEE"/>' } } },
          },
        ],
      },
      slides: [
        {
          children: [
            tableChild({
              ...grid,
              tableStyleId: guid,
              rows: [
                {
                  height: 952500,
                  cells: [{ text: "none", fill: { type: "none" } }, { text: "style" }],
                },
              ],
            }),
          ],
        },
      ],
    });
    expect(table.rows[0]!.cells[0]!.fill).toBeUndefined();
    expect(table.rows[0]!.cells[1]!.fill).toBe("EEEEEE");
  });

  it("preserves an explicit gradient cell fill", () => {
    const table = tableOf({
      slides: [
        {
          children: [
            tableChild({
              ...grid,
              rows: [
                {
                  height: 952500,
                  cells: [
                    {
                      text: "gradient",
                      fill: {
                        type: "gradient",
                        angle: 90,
                        stops: [
                          { position: 0, color: "FF0000" },
                          { position: 100, color: "0000FF" },
                        ],
                      },
                    },
                  ],
                },
              ],
            }),
          ],
        },
      ],
    });
    expect(table.rows[0]!.cells[0]!.fill).toMatchObject({
      type: "linear",
      stops: [
        { offset: 0, color: "#FF0000" },
        { offset: 1, color: "#0000FF" },
      ],
    });
  });
});
