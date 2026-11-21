import { describe, expect, it } from "vitest";

import { applyChartDataPatch, type ChartDataOptions } from "./chart-data";

describe("applyChartDataPatch", () => {
  it("edits category series while preserving scatter series", () => {
    const scatter = {
      name: "Trend",
      xValues: [1, 2],
      yValues: [3, 4],
    };
    const chart: ChartDataOptions = {
      categories: ["A", "B"],
      series: [
        scatter,
        { name: "Revenue", values: [10, 20] },
        { name: "Forecast", values: [12, 22] },
      ],
    };

    const result = applyChartDataPatch(chart, {
      categories: ["Q1", "Q2"],
      series: [
        { name: "Revenue", values: [11, 21] },
        { name: "Forecast", values: [13, 23] },
      ],
    });

    expect(result.categories).toEqual(["Q1", "Q2"]);
    expect(result.series).toEqual([
      scatter,
      {
        name: "Revenue",
        values: [11, 21],
        categoryPointCount: 2,
        valuePointCount: 2,
      },
      {
        name: "Forecast",
        values: [13, 23],
        categoryPointCount: 2,
        valuePointCount: 2,
      },
    ]);
  });
});
