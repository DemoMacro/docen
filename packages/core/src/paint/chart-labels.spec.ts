import type { LayoutDrawingMember } from "@docen/layout";
// @vitest-environment happy-dom
import type { IGroup } from "leafer-ui";
import { describe, expect, it } from "vitest";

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

const { Group, Text } = await import("leafer-ui");
const { paintChartMember } = await import("./chart");

type PaintedText = { text?: unknown };

function nodes(tree: IGroup): unknown[] {
  return [tree, ...(tree.children ?? []).flatMap((child) => nodes(child as IGroup))];
}

function texts(tree: IGroup): string[] {
  return nodes(tree)
    .filter((node): node is PaintedText => node instanceof Text)
    .map((node) => node.text)
    .filter((text): text is string => typeof text === "string");
}

describe("chart data-label overrides", () => {
  it("shows a parsed single-series legend", () => {
    const tree = new Group();
    paintChartMember(tree, {
      kind: "chart",
      x: 0,
      y: 0,
      width: 300,
      height: 180,
      chart: {
        type: "column",
        categories: ["First"],
        showLegend: true,
        series: [{ name: "Revenue", values: [1] }],
      },
    } satisfies Extract<LayoutDrawingMember, { kind: "chart" }>);

    expect(texts(tree)).toContain("Revenue");
  });

  it("falls back to chart-level data labels", () => {
    const tree = new Group();
    paintChartMember(tree, {
      kind: "chart",
      x: 0,
      y: 0,
      width: 400,
      height: 200,
      chart: {
        type: "column",
        categories: ["A", "B"],
        dataLabels: { showVal: true },
        series: [{ values: [12.3, 4.56] }],
      },
    } satisfies Extract<LayoutDrawingMember, { kind: "chart" }>);

    expect(texts(tree)).toContain("12.3");
    expect(texts(tree)).toContain("4.56");
  });

  it("renders a rich-text chart title", () => {
    const tree = new Group();
    paintChartMember(tree, {
      kind: "chart",
      x: 0,
      y: 0,
      width: 400,
      height: 220,
      chart: {
        type: "column",
        categories: ["A"],
        title: {
          text: {
            paragraphs: [{ children: [{ text: "Rich title" }] }],
          },
        },
        series: [{ values: [1] }],
      },
    } satisfies Extract<LayoutDrawingMember, { kind: "chart" }>);

    expect(texts(tree)).toContain("Rich title");
  });

  it("renders custom, deleted, and point-formatted labels", () => {
    const tree = new Group();
    paintChartMember(tree, {
      kind: "chart",
      x: 0,
      y: 0,
      width: 400,
      height: 200,
      chart: {
        type: "column",
        categories: ["A", "B", "C"],
        series: [
          {
            values: [0.5, 2.34, 3],
            formatCode: "0.00",
            dataLabels: {
              showVal: true,
              labels: [
                { index: 0, text: { text: "Custom" } },
                { index: 1, delete: true },
                { index: 2, numberFormat: "0.0%" },
              ],
            },
          },
        ],
      },
    } satisfies Extract<LayoutDrawingMember, { kind: "chart" }>);
    const labels = texts(tree);

    expect(labels).toContain("Custom");
    expect(labels).not.toContain("2.34");
    expect(labels).toContain("300%");
  });

  it("renders pie labels with custom and percent overrides", () => {
    const tree = new Group();
    paintChartMember(tree, {
      kind: "chart",
      x: 0,
      y: 0,
      width: 300,
      height: 200,
      chart: {
        type: "pie",
        categories: ["A", "B"],
        series: [
          {
            values: [0.5, 0.5],
            dataLabels: {
              showPercent: true,
              labels: [{ index: 0, text: { text: "Custom" } }],
            },
          },
        ],
      },
    } satisfies Extract<LayoutDrawingMember, { kind: "chart" }>);
    const labels = texts(tree);

    expect(labels).toContain("Custom");
    expect(labels).toContain("50%");
  });
});
