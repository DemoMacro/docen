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

  it("preserves lexical and sparse cache slots on an unchanged commit", () => {
    const sparseCategories = [
      { index: 0, text: "A" },
      { index: 2, text: "C" },
    ];
    const sparseValues = [
      { index: 0, value: "001", formatCode: "0.00" },
      null,
      { index: 2, value: 3 },
    ];
    const chart: ChartDataOptions = {
      categories: sparseCategories,
      series: [
        {
          name: "Revenue",
          categoryPointCount: 3,
          valuePointCount: 3,
          categorySource: {
            categories: sparseCategories,
            categoryPointCount: 3,
          },
          values: sparseValues,
        },
      ],
    };

    const result = applyChartDataPatch(chart, {
      categories: ["A", null, "C"],
      categorySourceIndices: [0, 1, 2],
      series: [{ sourceIndex: 0, name: "Revenue", values: sparseValues }],
    });

    expect(result.categories).toEqual(sparseCategories);
    expect(result.series?.[0]).toEqual({
      name: "Revenue",
      categoryPointCount: 3,
      valuePointCount: 3,
      categorySource: {
        categories: sparseCategories,
        categoryPointCount: 3,
      },
      values: sparseValues,
    });
    expect(chart.series?.[0]?.categorySource?.categories).toBe(sparseCategories);
  });

  it("uses explicit source rows when duplicate categories are deleted", () => {
    const categories = [
      { index: 0, text: "A" },
      { index: 1, text: "A" },
      { index: 2, text: "B" },
    ];
    const chart: ChartDataOptions = {
      categories,
      series: [
        {
          name: "Revenue",
          categoryPointCount: 3,
          valuePointCount: 3,
          categorySource: {
            categories,
            categoryPointCount: 3,
          },
          values: [
            { index: 0, value: 1 },
            { index: 1, value: 2 },
            { index: 2, value: 3 },
          ],
          dataPoints: [
            { index: 0, explosion: 1 },
            { index: 1, explosion: 2 },
            { index: 2, explosion: 3 },
          ],
          dataLabels: {
            labels: [
              { index: 0, showVal: true },
              { index: 2, showVal: true },
            ],
          },
        },
      ],
    };

    const result = applyChartDataPatch(chart, {
      categories: ["A", "B"],
      categorySourceIndices: [1, 2],
      series: [
        {
          sourceIndex: 0,
          name: "Revenue",
          values: [
            { index: 1, value: 2 },
            { index: 2, value: 3 },
          ],
        },
      ],
    });

    expect(result.categories).toEqual([
      { index: 0, text: "A" },
      { index: 1, text: "B" },
    ]);
    expect(chart.categories).toBe(categories);
    expect(chart.series?.[0]?.categorySource?.categories).toBe(categories);
    const series = result.series?.[0] as Extract<
      NonNullable<ChartDataOptions["series"]>[number],
      { values: unknown }
    >;
    expect(series.categorySource).toEqual({
      categories: [
        { index: 0, text: "A" },
        { index: 1, text: "B" },
      ],
      categoryPointCount: 2,
    });
    expect(series.values).toEqual([
      { index: 0, value: 2 },
      { index: 1, value: 3 },
    ]);
    expect(series.dataPoints).toEqual([
      { index: 0, explosion: 2 },
      { index: 1, explosion: 3 },
    ]);
    expect(series.dataLabels?.labels).toEqual([{ index: 1, showVal: true }]);
  });

  it("remaps cached points and overrides when a category row is deleted", () => {
    const categories = [
      { index: 0, text: "A" },
      { index: 1, text: "B" },
      { index: 2, text: "C" },
    ];
    const chart: ChartDataOptions = {
      categories,
      series: [
        {
          name: "Revenue",
          categoryPointCount: 3,
          valuePointCount: 3,
          categorySource: {
            categories,
            categoryPointCount: 3,
          },
          values: [
            { index: 0, value: "001", formatCode: "0.00" },
            { index: 1, value: 2 },
            { index: 2, value: 3 },
          ],
          dataPoints: [
            { index: 0, explosion: 1 },
            { index: 1, explosion: 2 },
            { index: 2, explosion: 3 },
          ],
          dataLabels: {
            labels: [
              { index: 0, showVal: true },
              { index: 2, showVal: true },
            ],
          },
        },
      ],
    };

    const result = applyChartDataPatch(chart, {
      categories: ["A", "C"],
      categorySourceIndices: [0, 2],
      series: [
        {
          sourceIndex: 0,
          name: "Revenue",
          values: [
            { index: 0, value: "001", formatCode: "0.00" },
            { index: 2, value: 3 },
          ],
        },
      ],
    });

    expect(result.categories).toEqual([
      { index: 0, text: "A" },
      { index: 1, text: "C" },
    ]);
    const series = result.series?.[0] as Extract<
      NonNullable<ChartDataOptions["series"]>[number],
      { values: unknown }
    >;
    expect(series.categoryPointCount).toBe(2);
    expect(series.valuePointCount).toBe(2);
    expect(series.categorySource).toEqual({
      categories: [
        { index: 0, text: "A" },
        { index: 1, text: "C" },
      ],
      categoryPointCount: 2,
    });
    expect(series.values).toEqual([
      { index: 0, value: "001", formatCode: "0.00" },
      { index: 1, value: 3 },
    ]);
    expect(series.dataPoints).toEqual([
      { index: 0, explosion: 1 },
      { index: 1, explosion: 3 },
    ]);
    expect(series.dataLabels?.labels).toEqual([
      { index: 0, showVal: true },
      { index: 1, showVal: true },
    ]);
  });
});
