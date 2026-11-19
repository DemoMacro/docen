import type { LayoutDrawingMember } from "@docen/layout";
// @vitest-environment happy-dom
import type { IGroup } from "leafer-ui";
import { describe, expect, it } from "vitest";

type Member = Extract<LayoutDrawingMember, { kind: "chartEx" }>;

Object.defineProperty(globalThis, "CanvasRenderingContext2D", {
  value: class {},
  configurable: true,
});
Object.defineProperty(globalThis, "Path2D", {
  value: class {},
  configurable: true,
});
Object.defineProperty(HTMLCanvasElement.prototype, "getContext", {
  value: () => ({
    setTransform: () => undefined,
    measureText: (text: string) => ({ width: text.length * 7 }),
  }),
  configurable: true,
});

function nodes(tree: IGroup): Array<unknown> {
  return [tree, ...((tree.children ?? []) as IGroup[]).flatMap(nodes)];
}

const { Group } = await import("leafer-ui");
const { paintChartExMember } = await import("./chart-ex");

type PaintedNode = {
  tag?: string;
  width?: number;
  fill?: string | Record<string, unknown>;
  text?: string;
};

function tagged(tree: IGroup, tag: string): PaintedNode[] {
  return nodes(tree)
    .map((node) => node as PaintedNode)
    .filter((node) => node.tag === tag);
}

function texts(tree: IGroup): string[] {
  return tagged(tree, "Text")
    .map((node) => node.text)
    .filter((text): text is string => text !== undefined);
}

function member(chartEx: unknown): Member {
  return { kind: "chartEx", x: 10, y: 20, width: 400, height: 220, chartEx };
}

function chartEx(layout: string): unknown {
  return {
    chartData: {
      data: [
        {
          id: 0,
          dimensions: [
            {
              type: "category",
              levels: [
                {
                  pointCount: 3,
                  points: [
                    { index: 0, value: "First" },
                    { index: 1, value: "Second" },
                    { index: 2, value: "Third" },
                  ],
                },
              ],
            },
            {
              type: "val",
              levels: [
                {
                  pointCount: 3,
                  points: [
                    { index: 0, value: 10 },
                    { index: 1, value: -4 },
                    { index: 2, value: 6 },
                  ],
                },
              ],
            },
          ],
        },
      ],
    },
    chart: {
      title: { text: { value: "ChartEx" } },
      plotArea: {
        region: {
          series: [
            {
              layout,
              text: { value: "Revenue" },
              dataId: 0,
              shapeProperties: { fill: { type: "solid", color: { hex: "123456" } } },
            },
          ],
        },
        axes: [
          { id: 0, scaling: { kind: "category" } },
          { id: 1, scaling: { kind: "value" }, majorGridlines: {} },
        ],
      },
      legend: {},
    },
  };
}

describe("paintChartExMember", () => {
  it("paints waterfall bars and axis furniture without coercing to ChartSpace", () => {
    const tree = new Group();
    paintChartExMember(tree, member(chartEx("waterfall")));
    expect(tagged(tree, "Rect").some((node) => node.width === 69.12)).toBe(true);
    expect(texts(tree)).toEqual(
      expect.arrayContaining(["ChartEx", "Revenue", "First", "Second", "Third"]),
    );
  });

  it("paints tiles from ChartEx values in their canonical order", () => {
    const tree = new Group();
    paintChartExMember(tree, member(chartEx("treemap")));
    const tiles = tagged(tree, "Rect");
    expect(tiles.some((tile) => tile.width === 162)).toBe(true);
    expect(tiles.some((tile) => tile.fill === "#123456")).toBe(true);
  });

  it("keeps unsupported ChartEx data visible and selectable", () => {
    const tree = new Group();
    paintChartExMember(
      tree,
      member({ chart: { plotArea: { region: { series: [{ layout: "regionMap" }] } } } }),
    );

    expect(texts(tree)).toContain("Region map");
    expect(tagged(tree, "Path")).toHaveLength(0);
  });
});
