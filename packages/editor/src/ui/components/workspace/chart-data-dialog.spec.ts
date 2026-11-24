// @vitest-environment happy-dom
import type { ChartValue } from "@docen/pptx";
import { describe, expect, it } from "vitest";

import {
  applyChartDataPatch,
  type ChartDataOptions,
  type ChartDataPatch,
} from "../../../chart-data";
import "./dialog";
import "./chart-data-dialog";

type DialogElement = HTMLElement & {
  show(chart: ChartDataOptions | null): void;
  applyGrid(): void;
};

async function commit(
  chart: ChartDataOptions,
  edit?: (root: ShadowRoot) => void,
): Promise<ChartDataPatch> {
  const dialog = document.createElement("docen-chart-data-dialog") as DialogElement;
  document.body.append(dialog);
  const patches: ChartDataPatch[] = [];
  dialog.addEventListener("chart:ok", (event) => {
    patches.push((event as CustomEvent<{ patch: ChartDataPatch }>).detail.patch);
  });
  dialog.show(chart);
  await Promise.resolve();
  const root = dialog.shadowRoot!;
  edit?.(root);
  root.querySelector<HTMLElement>('fluent-button[appearance="accent"]')!.click();
  dialog.remove();
  expect(patches).toHaveLength(1);
  return patches[0]!;
}

describe("chart-data-dialog", () => {
  const scatter = {
    name: "Measurements",
    xValues: [null, { index: 1, value: "001", formatCode: "000" }],
    yValues: ["12abc", 2, null],
    xFormula: "Sheet1!$A$2:$A$4",
    valueFormula: "Sheet1!$B$2:$B$4",
    xPointCount: false as const,
    yPointCount: 3,
  };
  const bubble = {
    ...scatter,
    name: "Bubbles",
    bubbleSize: [{ index: 2, value: "2.00", formatCode: "0.00" }],
    bubbleSizeFormula: "Sheet1!$C$2:$C$4",
    bubbleSizePointCount: 3,
  };

  it("round-trips an untouched mixed chart through the coordinate grid", async () => {
    const chart: ChartDataOptions = {
      title: { text: { paragraphs: [{ children: [{ text: "first" }, { text: " second" }] }] } },
      categories: [" A "],
      series: [scatter, { values: [1] }, bubble],
    };
    const patch = await commit(chart, (root) => {
      expect([...root.querySelectorAll("caption")].map((el) => el.textContent)).toEqual([
        "Measurements",
        "Bubbles",
      ]);
      expect([...root.querySelectorAll("th")].map((el) => el.textContent)).toEqual([
        "X",
        "Y",
        "X",
        "Y",
        "Bubble size",
      ]);
      expect(
        root.querySelector<HTMLInputElement>('[aria-label="Measurements · X · 2"]')?.value,
      ).toBe("001");
    });
    expect(patch).toEqual({});
    expect(applyChartDataPatch(chart, patch)).toEqual(chart);
  });

  it.each([
    ["X", "xValues", [{ index: 1, value: -25, formatCode: "000" }]],
    ["Y", "yValues", [-25]],
  ] as const)(
    "edits scatter %s without rewriting the other coordinate or its formula",
    async (label, axis, edited) => {
      const chart = { series: [bubble, scatter] };
      const patch = await commit(chart, (root) => {
        root.querySelector<HTMLInputElement>(`[aria-label="Measurements · ${label} · 2"]`)!.value =
          "-2.5e1";
      });
      const result = applyChartDataPatch(chart, JSON.parse(JSON.stringify(patch)));
      expect(result.series[0]).toBe(bubble);
      expect(result.series[1]).toEqual({
        ...scatter,
        [axis]: [scatter[axis][0], ...edited, ...scatter[axis].slice(2)],
      });
      expect(scatter.xValues[1]?.value).toBe("001");
    },
  );

  it("edits a sparse bubble size and appends a point while keeping the axis caches and references", async () => {
    const chart = { series: [bubble] };
    const patch = await commit(chart, (root) => {
      const size = root.querySelector<HTMLInputElement>(
        '[aria-label="Bubbles · Bubble size · 3"]',
      )!;
      expect(size.value).toBe("2.00");
      size.value = "12abc";
      root.querySelector<HTMLElement>('fluent-button[appearance="accent"]')!.click();
      expect(size.validity.customError).toBe(true);
      size.value = "5";
      size.dispatchEvent(new Event("input"));
      root.querySelector<HTMLElement>(".coordinates fluent-button")!.click();
      root.querySelector<HTMLInputElement>('[aria-label="Bubbles · Bubble size · 4"]')!.value = "6";
    });
    const result = applyChartDataPatch(chart, patch);
    expect(result.series[0]).toEqual({
      ...bubble,
      bubbleSize: [{ index: 2, value: 5, formatCode: "0.00" }, null, null, 6],
      bubbleSizePointCount: 4,
    });
    expect(result.series[0]?.xValues).toBe(bubble.xValues);
    expect(result.series[0]?.yValues).toBe(bubble.yValues);
    expect(bubble.bubbleSize[0]?.value).toBe("2.00");
  });
  it("fills a formula-only X cache without materializing the empty Y cache", async () => {
    const series = { ...scatter, xValues: [], yValues: [], xCache: false, yCache: false };
    const chart = { series: [series] };
    const patch = await commit(chart, (root) => {
      root.querySelector<HTMLInputElement>('[aria-label="Measurements · X · 1"]')!.value = "0";
    });
    expect(applyChartDataPatch(chart, patch).series).toEqual([
      { ...series, xValues: [0], xCache: true },
    ]);
  });

  it("renders and writes a far coordinate in space proportional to the point count", async () => {
    for (const index of [100, 1_000_000]) {
      const point = { index, value: "001", formatCode: "000" };
      const chart = { series: [{ name: "Sparse", xValues: [point], yValues: [] }] };
      const patch = await commit(chart, (root) => {
        const body = root.querySelector(".coordinates tbody")!;
        expect(body.children).toHaveLength(1);
        expect(body.querySelectorAll("input")).toHaveLength(2);
        expect(body.querySelector("th")?.textContent).toBe(String(index + 1));
        const [x, y] = body.querySelectorAll("input");
        expect(x!.value).toBe("001");
        x!.value = "2";
        y!.value = "3";
        root.querySelector<HTMLElement>(".coordinates fluent-button")!.click();
        expect(body.children).toHaveLength(2);
        body.querySelector<HTMLInputElement>(`[aria-label="Sparse · X · ${index + 2}"]`)!.value =
          "4";
      });
      const result = applyChartDataPatch(chart, patch).series[0]!;
      expect(result.xValues).toHaveLength(2);
      expect(result.yValues).toHaveLength(1);
      expect(result.xValues).toEqual([
        { ...point, value: 2 },
        { index: index + 1, value: 4 },
      ]);
      expect(result.yValues).toEqual([{ index, value: 3 }]);
      expect(point.value).toBe("001");
    }
  });

  it("keeps small holes editable and appends after the series' declared extent", async () => {
    const index = 100;
    const chart = {
      series: [
        {
          name: "Sparse",
          xValues: [{ index, value: 1 }],
          yValues: [],
          bubbleSize: [{ index: index + 2, value: 2 }],
          bubbleSizePointCount: index + 5,
        },
      ],
    };
    const patch = await commit(chart, (root) => {
      const inputAt = (axis: string, slot: number) =>
        root.querySelector<HTMLInputElement>(`[aria-label="Sparse · ${axis} · ${slot + 1}"]`)!;
      expect(root.querySelectorAll(".coordinates tbody tr")).toHaveLength(5);
      inputAt("Y", index + 1).value = "3";
      root.querySelector<HTMLElement>(".coordinates fluent-button")!.click();
      inputAt("Bubble size", index + 5).value = "4";
    });
    expect(applyChartDataPatch(chart, patch).series[0]).toEqual({
      ...chart.series[0],
      yValues: [{ index: index + 1, value: 3 }],
      bubbleSize: [...chart.series[0]!.bubbleSize, { index: index + 5, value: 4 }],
      bubbleSizePointCount: index + 6,
      yPointCount: index + 2,
    });
  });

  it("compacts an edited positional cache with a large empty span", async () => {
    const index = 10_000;
    const xValues: ChartValue[] = [];
    xValues[index] = "003";
    const chart = { series: [{ name: "Positional", xValues, yValues: [] }] };
    const patch = await commit(chart, (root) => {
      expect(root.querySelectorAll(".coordinates tbody tr")).toHaveLength(1);
      root.querySelector<HTMLInputElement>(`[aria-label="Positional · X · ${index + 1}"]`)!.value =
        "4";
    });
    expect(applyChartDataPatch(chart, patch).series[0]?.xValues).toEqual([{ index, value: 4 }]);
    expect(xValues[index]).toBe("003");
  });

  it("keeps raw lexical and sparse cache values on open-confirm", async () => {
    const values: ChartValue[] = [
      { index: 0, value: "001", formatCode: "0.00" },
      null,
      { index: 2, value: 3 },
    ];
    const patch = await commit({
      categories: [
        { index: 0, text: "A" },
        { index: 2, text: "C" },
      ],
      series: [{ name: "Revenue", values }],
    });

    expect(patch.categories).toEqual(["A", null, "C"]);
    expect(patch.series?.[0]?.values).toEqual(values);
  });

  it("keeps sparse points attached while deleting a category row", async () => {
    const values: ChartValue[] = [
      { index: 0, value: "001", formatCode: "0.00" },
      null,
      { index: 2, value: 3 },
    ];
    const dialog = document.createElement("docen-chart-data-dialog") as DialogElement;
    document.body.append(dialog);
    const patches: ChartDataPatch[] = [];
    dialog.addEventListener("chart:ok", (event) => {
      patches.push((event as CustomEvent<{ patch: ChartDataPatch }>).detail.patch);
    });
    dialog.show({
      categories: [
        { index: 0, text: "A" },
        { index: 1, text: "B" },
        { index: 2, text: "C" },
      ],
      series: [{ name: "Revenue", values }],
    });
    await Promise.resolve();
    dialog.shadowRoot?.querySelectorAll<HTMLElement>(".grid > fluent-button")[3]?.click();
    dialog.applyGrid();
    dialog.remove();

    expect(patches[0]?.categories).toEqual(["A", "C"]);
    expect(patches[0]?.categorySourceIndices).toEqual([0, 2]);
    expect(patches[0]?.series?.[0]?.values).toEqual([
      { index: 0, value: "001", formatCode: "0.00" },
      { index: 2, value: 3 },
    ]);
  });

  it("passes explicit source rows when duplicate categories are deleted", async () => {
    const dialog = document.createElement("docen-chart-data-dialog") as DialogElement;
    document.body.append(dialog);
    const patches: ChartDataPatch[] = [];
    dialog.addEventListener("chart:ok", (event) => {
      patches.push((event as CustomEvent<{ patch: ChartDataPatch }>).detail.patch);
    });
    dialog.show({
      categories: [
        { index: 0, text: "A" },
        { index: 1, text: "A" },
        { index: 2, text: "B" },
      ],
      series: [
        {
          name: "Revenue",
          values: [
            { index: 0, value: 1 },
            { index: 1, value: 2 },
            { index: 2, value: 3 },
          ],
        },
      ],
    });
    await Promise.resolve();

    dialog.shadowRoot?.querySelectorAll<HTMLElement>(".grid > fluent-button")[2]?.click();
    dialog.applyGrid();
    dialog.remove();

    expect(patches[0]?.categories).toEqual(["A", "B"]);
    expect(patches[0]?.categorySourceIndices).toEqual([1, 2]);
    expect(patches[0]?.series?.[0]?.values).toEqual([
      { index: 1, value: 2 },
      { index: 2, value: 3 },
    ]);
  });

  it("does not coerce invalid lexical values while preserving source points", async () => {
    const dialog = document.createElement("docen-chart-data-dialog") as DialogElement;
    document.body.append(dialog);
    const patches: ChartDataPatch[] = [];
    dialog.addEventListener("chart:ok", (event) => {
      patches.push((event as CustomEvent<{ patch: ChartDataPatch }>).detail.patch);
    });
    const values: ChartValue[] = [
      { index: 0, value: "12abc", formatCode: "General" },
      { index: 1, value: "001", formatCode: "0.00" },
      null,
    ];
    dialog.show({
      categories: [
        { index: 0, text: "A" },
        { index: 1, text: "B" },
        { index: 2, text: "C" },
      ],
      series: [{ name: "Revenue", values }],
    });
    await Promise.resolve();

    const inputs = [
      ...dialog.shadowRoot!.querySelectorAll<HTMLElement & { value: string }>(
        ".grid > fluent-text-input",
      ),
    ];
    expect(inputs.map(({ value }) => value)).toEqual(["Revenue", "A", "", "B", "1", "C", ""]);
    const nameCount = 1;
    const perRow = 2;
    inputs[nameCount + perRow * 2 + 1]!.value = "12abc";

    dialog.applyGrid();
    dialog.remove();

    expect(patches[0]?.series?.[0]?.values).toEqual(values);
  });
});
