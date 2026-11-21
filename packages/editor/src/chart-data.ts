import type { CategoryPointOptions, ChartOptions, ChartValue } from "@docen/pptx";

import { chartTitleWithText } from "./document/chart-text";

export interface ChartDataPatch {
  title?: string;
  categories?: string[];
  series?: { name?: string; values?: (number | null)[] }[];
}

type ChartDataSeries = NonNullable<ChartOptions["series"]>[number];

export type ChartDataOptions = Omit<
  Pick<ChartOptions, "title" | "categories" | "series">,
  "series"
> & { series?: readonly ChartDataSeries[] };

function categoryWithText(
  previous: string | CategoryPointOptions | undefined,
  text: string,
): string | CategoryPointOptions {
  return typeof previous === "string" || previous === undefined ? text : { ...previous, text };
}

export function valueWithNumber(previous: ChartValue, value: number | null): ChartValue {
  if (value === null) return null;
  return previous !== null && typeof previous === "object" ? { ...previous, value } : value;
}

function syncPointCounts(
  series: readonly ChartDataSeries[],
  previous: readonly ChartDataSeries[],
  categoriesLength: number | undefined,
  valuesLengths: readonly (number | undefined)[],
): ChartDataSeries[] {
  let valueSeriesIndex = 0;
  return series.map((entry, index) => {
    if (!("values" in entry)) return entry;
    const length = valuesLengths[valueSeriesIndex];
    valueSeriesIndex += 1;
    if (length === undefined) return entry;
    const next = { ...entry };
    if (
      categoriesLength !== undefined &&
      previous[index]?.categoryPointCount !== false &&
      next.categoryPointCount !== false
    )
      next.categoryPointCount = categoriesLength;
    if (previous[index]?.valuePointCount !== false && next.valuePointCount !== false)
      next.valuePointCount = length;
    if (next.dataPoints) next.dataPoints = next.dataPoints.filter((point) => point.index < length);
    if (next.dataLabels?.labels)
      next.dataLabels = {
        ...next.dataLabels,
        labels: next.dataLabels.labels.filter((label) => label.index < length),
      };
    return next;
  });
}

export function applyChartDataPatch<T extends ChartDataOptions>(
  chart: T,
  patch: ChartDataPatch,
): T {
  const next: ChartDataOptions = { ...chart };
  if (patch.title !== undefined) {
    if (patch.title) next.title = chartTitleWithText(chart.title ?? "", patch.title);
    else delete next.title;
  }
  if (patch.categories)
    next.categories = patch.categories.map((text, index) =>
      categoryWithText(chart.categories?.[index], text),
    );
  if (patch.series) {
    const previous = chart.series ?? [];
    const nextSeries: ChartDataSeries[] = [];
    const valuesLengths: number[] = [];
    let categoryIndex = 0;
    for (const entry of previous) {
      if (!("values" in entry)) {
        nextSeries.push(entry);
        continue;
      }
      const edited = patch.series[categoryIndex];
      if (!edited) {
        categoryIndex += 1;
        continue;
      }
      valuesLengths.push(edited.values?.length ?? entry.values.length);
      nextSeries.push({
        ...entry,
        name: edited.name
          ? categoryWithText(entry.name, edited.name)
          : (entry.name ?? `Series ${categoryIndex + 1}`),
        values: edited.values
          ? edited.values.map((value, point) => valueWithNumber(entry.values[point] ?? 0, value))
          : [...entry.values],
      });
      categoryIndex += 1;
    }
    while (categoryIndex < patch.series.length) {
      const edited = patch.series[categoryIndex]!;
      valuesLengths.push(edited.values?.length ?? 0);
      nextSeries.push({
        name: edited.name || `Series ${categoryIndex + 1}`,
        values: (edited.values ?? []).map((value) => value),
      });
      categoryIndex += 1;
    }
    next.series = syncPointCounts(nextSeries, previous, patch.categories?.length, valuesLengths);
  }
  return { ...chart, ...next };
}
