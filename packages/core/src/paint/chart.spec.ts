import type { LayoutDrawingMember } from "@docen/layout";
// @vitest-environment happy-dom
import type { IGroup } from "leafer-ui";
import { describe, expect, it } from "vitest";

import { cuboidFaces, projectChartVolume } from "./chart-projection";
import { chartShapeHit, type DrawingHitBox } from "./context";

type PaintedPath = { path?: string; stroke?: string; fill?: unknown };
type PaintedText = { text?: unknown; x?: number; y?: number; fontSize?: number; textWrap?: string };
type PaintedPoint = { x?: number };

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

const { Ellipse, Group, Path, Text } = await import("leafer-ui");
const { paintChartMember } = await import("./chart");

function nodes(tree: IGroup): unknown[] {
  return [tree, ...(tree.children ?? []).flatMap((child) => nodes(child as IGroup))];
}

function paths(tree: IGroup): PaintedPath[] {
  return nodes(tree).filter((node): node is PaintedPath => node instanceof Path);
}

function textOf(tree: IGroup): string[] {
  return nodes(tree)
    .filter((node): node is PaintedText => node instanceof Text)
    .map((node) => node.text)
    .filter((text): text is string => typeof text === "string");
}

function textNodes(tree: IGroup): PaintedText[] {
  return nodes(tree).filter((node): node is PaintedText => node instanceof Text);
}

function member(
  chart: unknown,
  width = 400,
  height = 200,
): Extract<LayoutDrawingMember, { kind: "chart" }> {
  return { kind: "chart", x: 0, y: 0, width, height, chart };
}

describe("paintChartMember", () => {
  it.each([false, true])("honors the category label interval (3D: %s)", (threeD) => {
    const tree = new Group();
    const chart = {
      type: "column",
      threeD,
      showLegend: false,
      axes: [{ kind: "category", tickLabelSkip: 2 }],
      categories: ["A", "B", "C", "D", "E"],
      series: [{ values: [1, 2, 3, 4, 5] }],
    };
    paintChartMember(tree, member(chart));
    expect(textOf(tree).filter((text) => chart.categories.includes(text))).toEqual(["A", "C", "E"]);
    const allLabels = new Group();
    paintChartMember(allLabels, member({ ...chart, axes: [{ kind: "category" }] }));
    expect(paths(tree).map((item) => item.path)).toEqual(paths(allLabels).map((item) => item.path));
  });

  it("honors the series label interval on the depth axis", () => {
    const tree = new Group();
    paintChartMember(
      tree,
      member({
        type: "column",
        threeD: true,
        grouping: "standard",
        showLegend: false,
        axes: [{ kind: "series", tickLabelSkip: 2 }],
        series: [{ values: [1] }, { values: [2] }, { values: [3] }],
      }),
    );
    expect(textOf(tree).filter((text) => text.startsWith("Series"))).toEqual([
      "Series 1",
      "Series 3",
    ]);
  });

  it.each(["column", "bar"])(
    "anchors 3D %s category labels at the requested axis position",
    (type) => {
      function paint(position: "low" | "high" | "nextTo", crossesAt: number) {
        const tree = new Group();
        paintChartMember(
          tree,
          member({
            type,
            threeD: true,
            view3D: { rotX: 0, rotY: 0, perspective: 0 },
            showLegend: false,
            axes: [
              { kind: "category", tickLabelPosition: position },
              { kind: "value", scaling: { min: -5, max: 5 }, crossesAt },
            ],
            categories: ["A"],
            series: [{ values: [3] }],
          }),
        );
        return { tree, category: textNodes(tree).find((node) => node.text === "A")! };
      }

      const low = paint("low", 0);
      const high = paint("high", 0);
      const crossing = paint("nextTo", 2);
      const atZero = paint("nextTo", 0);
      const coordinate = type === "column" ? "y" : "x";
      const direction = type === "column" ? -1 : 1;
      expect(
        (crossing.category[coordinate]! - atZero.category[coordinate]!) * direction,
      ).toBeGreaterThan(0);
      expect(
        (crossing.category[coordinate]! - low.category[coordinate]!) * direction,
      ).toBeGreaterThan(0);
      expect(
        (high.category[coordinate]! - crossing.category[coordinate]!) * direction,
      ).toBeGreaterThan(0);
      expect(
        paths(crossing.tree)
          .filter((path) => path.fill)
          .map((path) => path.path),
      ).toEqual(
        paths(atZero.tree)
          .filter((path) => path.fill)
          .map((path) => path.path),
      );
    },
  );

  it("paints standard 3D columns in depth lanes and keeps empty categories", () => {
    const tree = new Group();
    const hitBoxes: DrawingHitBox[] = [];
    paintChartMember(
      tree,
      member({
        type: "column",
        threeD: true,
        grouping: "standard",
        view3D: { rotX: 20, rotY: 25, perspective: 30 },
        axes: [{ kind: "series" }],
        showLegend: false,
        categories: ["A", "B", "C"],
        series: [
          { name: "North", values: [2, null, 3] },
          { name: "South", values: [1] },
        ],
      }),
      {
        ctx: {
          metrics: { normalRatio: () => 1.2 },
          flow: {
            pageWidthPx: 400,
            pageHeightPx: 200,
            contentWidthPx: 400,
            contentHeightPx: 200,
            contentLeftPx: 0,
            contentTopPx: 0,
          },
          pageCount: 1,
          pageIndex: 0,
          layer: "body",
          rerender() {},
          hitBoxes,
        },
        para: { kind: "paragraph", heightPx: 0, beforePx: 0, afterPx: 0, inline: [], lines: [] },
        index: 0,
        kind: "drawing",
        ox: 30,
        oy: 50,
      },
    );
    const faces = paths(tree).filter((path) => path.fill && path.path?.endsWith(" Z"));
    expect(faces).toHaveLength(9);
    expect(new Set(faces.map((face) => face.path)).size).toBe(9);
    expect(textOf(tree)).toEqual(expect.arrayContaining(["North", "South", "A", "B", "C"]));
    expect(textNodes(tree).find((node) => node.text === "C")?.textWrap).toBe("none");
    const target = hitBoxes.find((hit) => hit.chartPart?.series === 0 && hit.chartPart.point === 2);
    const shape = target?.chartPart?.shape;
    expect(shape?.kind).toBe("poly");
    if (shape?.kind !== "poly") return;
    const x = shape.pts.reduce((sum, point) => sum + point[0], 0) / shape.pts.length;
    const y = shape.pts.reduce((sum, point) => sum + point[1], 0) / shape.pts.length;
    expect(chartShapeHit(shape, x, y)).toBe(true);
    expect(chartShapeHit(shape, x - 400, y)).toBe(false);
    expect(hitBoxes.some((hit) => hit.chartPart?.point === 1)).toBe(false);
  });

  it("keeps the percentage axis of a 3D value stack within 100 percent", () => {
    const tree = new Group();
    paintChartMember(
      tree,
      member({
        type: "column",
        threeD: true,
        grouping: "percentStacked",
        showLegend: false,
        categories: ["A"],
        series: [{ values: [2] }, { values: [3] }],
      }),
    );
    expect(textOf(tree)).toEqual(expect.arrayContaining(["0%", "20%", "100%"]));
    expect(textOf(tree)).not.toContain("120%");
  });

  it.each(["ascending", "descending"])(
    "reserves the visual edge for a long high label on a 3D bar chart (%s)",
    (orientation) => {
      const tree = new Group();
      const category = "A long category label";
      paintChartMember(
        tree,
        member({
          type: "bar",
          threeD: true,
          view3D: { rotX: 0, rotY: 0, perspective: 0 },
          showLegend: false,
          axes: [
            { kind: "category", tickLabelPosition: "high" },
            { kind: "value", scaling: { orientation } },
          ],
          categories: [category],
          series: [{ values: [3] }],
        }),
      );
      const label = textNodes(tree).find((node) => node.text === category)!;
      expect(label.x).toBeGreaterThanOrEqual(0);
      expect(label.x! + category.length * 7).toBeLessThanOrEqual(400);
    },
  );

  it("uses the series accent for all of its 3D columns in a multi-series chart", () => {
    const tree = new Group();
    paintChartMember(
      tree,
      member({
        type: "column",
        threeD: true,
        view3D: { rotX: 0, rotY: 0, perspective: 0 },
        categories: ["A", "B"],
        series: [{ values: [2, 3] }, { values: [1, 4] }],
      }),
    );
    const fills = paths(tree).flatMap((path) => (typeof path.fill === "string" ? [path.fill] : []));
    expect(fills.sort()).toEqual(["#4472C4", "#4472C4", "#ED7D31", "#ED7D31"]);
  });

  it("uses the owner theme accents when the chart omits explicit fills", () => {
    const tree = new Group();
    paintChartMember(tree, {
      ...member({
        type: "column",
        threeD: true,
        view3D: { rotX: 0, rotY: 0, perspective: 0 },
        series: [{ values: [2] }, { values: [1] }],
      }),
      accents: ["4F81BD", "C0504D"],
    });
    expect(
      paths(tree)
        .flatMap((path) => (typeof path.fill === "string" ? [path.fill] : []))
        .sort(),
    ).toEqual(["#4F81BD", "#C0504D"]);
  });

  it("keeps indexed blank values in their category slots", () => {
    const tree = new Group();
    paintChartMember(
      tree,
      member({
        type: "line",
        categories: ["A", "B", "C"],
        series: [{ values: [null, { index: 1, value: 4 }, { index: 2, value: 6 }] }],
      }),
    );
    const series = paths(tree).find((path) => path.stroke === "#70AD47");
    expect(series?.path).toBe("M 233 71.71428571428572 L 337.6666666666667 34.571428571428584");
  });

  it("reads indexed categories and series names", () => {
    const tree = new Group();
    paintChartMember(
      tree,
      member({
        type: "line",
        categories: [
          { index: 0, text: "First" },
          { index: 1, text: "Second" },
        ],
        series: [
          { name: { index: 0, text: "Revenue" }, values: [1, 2] },
          { name: { index: 1, text: "Cost" }, values: [2, 1] },
        ],
      }),
    );
    const labels = textOf(tree);
    expect(labels).toContain("First");
    expect(labels).toContain("Second");
    expect(labels).toContain("Revenue");
    expect(labels).toContain("Cost");
  });

  it("expands sparse category points to their declared slots", () => {
    const tree = new Group();
    paintChartMember(
      tree,
      member({
        type: "line",
        categoryPointCount: 3,
        categories: [{ index: 2, text: "Third" }],
        series: [{ values: [1, null, 3] }],
      }),
    );

    expect(textOf(tree)).toContain("Third");
  });

  it("uses PowerPoint's chart furniture bounds and explicit rich-text sizes", () => {
    const tree = new Group();
    paintChartMember(
      tree,
      member(
        {
          sourcePath: "ppt/charts/chart1.xml",
          type: "column",
          categories: ["a", "b", "c", "d"],
          series: [{ values: [1, 2, 3, 4] }],
          title: {
            text: {
              paragraphs: [{ children: [{ text: "title" }] }],
            },
            textProperties: {
              paragraphs: [{ properties: { defaultRunProperties: { size: 18.62 } } }],
            },
          },
          showLegend: true,
          legendPosition: "bottom",
        },
        1104,
        457,
      ),
    );
    const title = textNodes(tree).find((node) => node.text === "title")!;
    const axis = textNodes(tree).find((node) => node.text === "4")!;
    const category = textNodes(tree).find((node) => node.text === "a")!;
    expect(title.x).toBeCloseTo(172 + (1104 - 315) / 2 - 35 / 2, 5);
    expect(title.y).toBe(10);
    expect(title.fontSize).toBeCloseTo((18.62 * 4) / 3, 5);
    expect(axis.x).toBe(4);
    expect(category.text).toBe("a");
    expect(paths(tree).some((path) => path.path?.startsWith("M 172 "))).toBe(true);
  });

  it("honors an explicit value-axis range", () => {
    const tree = new Group();
    paintChartMember(
      tree,
      member({
        type: "line",
        categories: ["A", "B"],
        series: [{ values: [3, 4] }],
        axes: [
          {
            kind: "value",
            position: "left",
            scaling: { min: 2, max: 6 },
          },
        ],
      }),
    );
    const labels = textOf(tree);

    expect(labels).toContain("2");
    expect(labels).toContain("2.8");
    expect(labels).toContain("6");
  });

  it("aligns scatter values without dropping blank slots", () => {
    const tree = new Group();
    paintChartMember(
      tree,
      member({
        type: "scatter",
        series: [
          {
            xValues: [
              { index: 0, value: 0 },
              { index: 1, value: 2 },
            ],
            values: [null, { index: 1, value: 3 }],
          },
        ],
      }),
    );
    const points = nodes(tree).filter((node): node is PaintedPoint => node instanceof Ellipse);
    expect(points).toHaveLength(1);
    expect(points[0]?.x).toBeCloseTo(357.95454545454544);
  });
});

describe("3D chart projection", () => {
  const plot = { x: 8, y: 16, width: 240, height: 150, depth: 72 };

  it("keeps right-angle axes orthogonal regardless of perspective", () => {
    const view = { rotX: 25, rotY: 30, rAngAx: true };
    const project = projectChartVolume(plot, { ...view, perspective: 20 });
    const wide = projectChartVolume(plot, { ...view, perspective: 90 });
    expect(project([30, 40, 50])).toEqual(wide([30, 40, 50]));
    expect(project([0, 0, 0]).x).toBeCloseTo(project([0, 150, 0]).x);
    expect(project([0, 0, 0]).y).toBeCloseTo(project([240, 0, 0]).y);
  });

  it("culls hidden cuboid faces and changes geometry as the camera rotates", () => {
    const front = projectChartVolume(plot, { rotX: 0, rotY: 0, perspective: 0 });
    const turned = projectChartVolume(plot, { rotX: 20, rotY: 30, perspective: 0 });
    expect(cuboidFaces(front, [20, 30, 10], [40, 80, 30])).toHaveLength(1);
    expect(cuboidFaces(turned, [20, 30, 10], [40, 80, 30])).toHaveLength(3);
    expect(front([40, 80, 30]).x).not.toBeCloseTo(turned([40, 80, 30]).x);
  });
});
