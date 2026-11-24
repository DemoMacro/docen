// @vitest-environment happy-dom
import type { ChartValue } from "@docen/pptx";
import { describe, expect, it } from "vitest";

import type { ChartDataOptions, ChartDataPatch } from "../../../chart-data";
import "./dialog";
import "./chart-data-dialog";

type DialogElement = HTMLElement & {
  show(chart: ChartDataOptions | null): void;
  applyGrid(): void;
};

async function commit(chart: ChartDataOptions): Promise<ChartDataPatch> {
  const dialog = document.createElement("docen-chart-data-dialog") as DialogElement;
  document.body.append(dialog);
  const patches: ChartDataPatch[] = [];
  dialog.addEventListener("chart:ok", (event) => {
    patches.push((event as CustomEvent<{ patch: ChartDataPatch }>).detail.patch);
  });
  dialog.show(chart);
  await Promise.resolve();
  dialog.applyGrid();
  dialog.remove();
  expect(patches).toHaveLength(1);
  return patches[0]!;
}

describe("chart-data-dialog", () => {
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
