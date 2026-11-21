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

  it("keeps each remaining series attached to its original data when one is removed", () => {
    const chart: ChartDataOptions = {
      series: [
        { name: "Revenue", values: [10, 20], dataPoints: [{ index: 0, explosion: 10 }] },
        { name: "Costs", values: [4, 8], dataPoints: [{ index: 0, explosion: 20 }] },
        { name: "Profit", values: [6, 12], dataPoints: [{ index: 0, explosion: 30 }] },
      ],
    };

    const result = applyChartDataPatch(chart, {
      series: [
        { sourceIndex: 0, name: "Revenue", values: [11, 21] },
        { sourceIndex: 2, name: "Profit", values: [7, 13] },
      ],
    });

    expect(result.series).toEqual([
      {
        name: "Revenue",
        values: [11, 21],
        dataPoints: [{ index: 0, explosion: 10 }],
        valuePointCount: 2,
      },
      {
        name: "Profit",
        values: [7, 13],
        dataPoints: [{ index: 0, explosion: 30 }],
        valuePointCount: 2,
      },
    ]);
  });
});
