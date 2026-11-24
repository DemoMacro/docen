import type { CategoryPointOptions, ChartOptions, ChartValue } from "@docen/pptx";

import { chartTitleWithText } from "./document/chart-text";

export interface ChartDataPatch {
  title?: string;
  categories?: (string | null)[];
  categorySourceIndices?: (number | null)[];
  series?: { sourceIndex?: number; name?: string; values?: ChartValue[] }[];
  coordinates?: CoordinateEdit[];
}

export type CoordinateAxis = "xValues" | "yValues" | "bubbleSize";
export const MAX_COORDINATE_GAP = 8;
export interface CoordinateEdit {
  sourceIndex: number;
  axis: CoordinateAxis;
  points: { index: number; value: number | null }[];
}

export function coordinatePositions(values: readonly ChartValue[]): Map<number, number> {
  const positions = new Map<number, number>();
  values.forEach((value, position) => {
    if (value !== null) positions.set(typeof value === "object" ? value.index : position, position);
  });
  return positions;
}

function editCoordinates(
  entry: ChartDataSeries,
  { axis, points }: CoordinateEdit,
): ChartDataSeries {
  if (!("xValues" in entry)) return entry;
  const source =
    axis === "bubbleSize" ? ("bubbleSize" in entry ? entry.bubbleSize : undefined) : entry[axis];
  if (!source || !points.length) return entry;
  const positions = coordinatePositions(source);
  const compact = source.length > (positions.size + 1) * (MAX_COORDINATE_GAP + 1);
  const values = compact ? [] : source.slice();
  if (compact) {
    for (const [index, position] of positions) {
      const point = source[position]!;
      positions.set(index, values.length);
      values.push(typeof point === "object" ? point : { index, value: point });
    }
  }
  let requiredCount = compact ? source.length : 0;
  for (const { index, value } of points) {
    const position = positions.get(index);
    if (position !== undefined) {
      values[position] = valueWithNumber(values[position] ?? null, value);
    } else if (value === null) {
      continue;
    } else if (index - values.length > MAX_COORDINATE_GAP || values[index] != null) {
      positions.set(index, values.length);
      values.push({ index, value });
    } else {
      while (values.length < index) values.push(null);
      positions.set(index, index);
      values[index] = value;
    }
    if (value !== null) requiredCount = Math.max(requiredCount, index + 1);
  }
  const next = { ...entry, [axis]: values };
  const countKey =
    axis === "xValues"
      ? "xPointCount"
      : axis === "yValues"
        ? "yPointCount"
        : "bubbleSizePointCount";
  const count =
    countKey === "bubbleSizePointCount"
      ? "bubbleSizePointCount" in entry
        ? entry.bubbleSizePointCount
        : undefined
      : entry[countKey];
  return {
    ...next,
    ...(count !== false && requiredCount > (count ?? values.length)
      ? { [countKey]: requiredCount }
      : {}),
    ...(axis === "xValues" && entry.xCache === false ? { xCache: true } : {}),
    ...(axis === "yValues" && entry.yCache === false ? { yCache: true } : {}),
    ...(axis === "yValues" && entry.valueCache === false ? { valueCache: true } : {}),
  };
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

export function valueWithNumber(previous: ChartValue, value: ChartValue): ChartValue {
  if (value === null) return null;
  if (typeof value !== "number") return value;
  return previous !== null && typeof previous === "object" ? { ...previous, value } : value;
}

type CategoryRowMap = {
  sourceAt(index: number): number | undefined;
  targetAt(sourceIndex: number): number | undefined;
};

function categorySlotOf(value: string | CategoryPointOptions, index: number): number {
  return typeof value === "string" ? index : value.index;
}

function categorySlotsOf(
  categories: readonly (string | CategoryPointOptions)[],
): Map<number, string | CategoryPointOptions> {
  return new Map(categories.map((category, index) => [categorySlotOf(category, index), category]));
}

function categoryRows(
  next: readonly (string | null)[],
  sourceIndices: readonly (number | null)[] | undefined,
): CategoryRowMap | undefined {
  if (!sourceIndices || sourceIndices.length !== next.length) return undefined;
  const targetBySource = new Map<number, number>();
  sourceIndices.forEach((sourceIndex, index) => {
    if (typeof sourceIndex === "number" && !targetBySource.has(sourceIndex))
      targetBySource.set(sourceIndex, index);
  });
  return {
    sourceAt: (index) => sourceIndices[index] ?? undefined,
    targetAt: (sourceIndex) => targetBySource.get(sourceIndex),
  };
}

function patchCategories(
  previous: readonly (string | CategoryPointOptions)[] | undefined,
  next: readonly (string | null)[],
  rowMap: CategoryRowMap | undefined,
): (string | CategoryPointOptions)[] {
  const previousBySlot = categorySlotsOf(previous ?? []);
  return next.flatMap((text, slot) => {
    if (text === null) return [];
    const bySlot = !rowMap && next.includes(null);
    const sourceIndex = rowMap?.sourceAt(slot) ?? slot;
    const updated = categoryWithText(
      !rowMap && !bySlot ? previous?.[slot] : previousBySlot.get(sourceIndex),
      text,
    );
    if (!rowMap) return [updated];
    const index = rowMap.targetAt(sourceIndex);
    return [index === undefined || typeof updated === "string" ? updated : { ...updated, index }];
  });
}

function syncPointCounts(
  series: readonly ChartDataSeries[],
  previous: readonly ChartDataSeries[],
  previousIndices: readonly (number | undefined)[],
  categoriesLength: number | undefined,
  valuesLengths: readonly (number | undefined)[],
  rowMap?: CategoryRowMap,
): ChartDataSeries[] {
  let valueSeriesIndex = 0;
  return series.map((entry, index) => {
    if (!("values" in entry)) return entry;
    const length = valuesLengths[valueSeriesIndex];
    valueSeriesIndex += 1;
    if (length === undefined) return entry;
    const next = { ...entry };
    const previousEntry =
      previousIndices[index] === undefined ? undefined : previous[previousIndices[index]!];
    if (
      categoriesLength !== undefined &&
      previousEntry?.categoryPointCount !== false &&
      next.categoryPointCount !== false
    )
      next.categoryPointCount = categoriesLength;
    if (previousEntry?.valuePointCount !== false && next.valuePointCount !== false)
      next.valuePointCount = length;
    if (next.dataPoints)
      next.dataPoints = next.dataPoints.flatMap((point) => {
        const index = rowMap ? rowMap.targetAt(point.index) : point.index;
        return index !== undefined && index < length ? [{ ...point, index }] : [];
      });
    if (next.dataLabels?.labels)
      next.dataLabels = {
        ...next.dataLabels,
        labels: next.dataLabels.labels.flatMap((label) => {
          const index = rowMap ? rowMap.targetAt(label.index) : label.index;
          return index !== undefined && index < length ? [{ ...label, index }] : [];
        }),
      };
    return next;
  });
}

function syncCategorySources(
  series: readonly ChartDataSeries[],
  previous: readonly ChartDataSeries[],
  previousIndices: readonly (number | undefined)[],
  categories: readonly (string | null)[],
  rowMap: CategoryRowMap | undefined,
): void {
  series.forEach((entry, index) => {
    if (!("values" in entry)) return;
    const source = entry.categorySource;
    if (!source?.categories || source.categoryLabels || source.multiLevelCategories) return;
    const previousIndex = previousIndices[index];
    const previousEntry = previousIndex === undefined ? undefined : previous[previousIndex];
    const previousCategories = previousEntry?.categorySource?.categories;
    if (previousCategories?.length !== source.categories.length) return;
    const nextSource = { ...source };
    nextSource.categories = patchCategories(previousCategories, categories, rowMap);
    if (source.categoryPointCount !== false) nextSource.categoryPointCount = categories.length;
    entry.categorySource = nextSource;
  });
}

export function applyChartDataPatch<T extends ChartDataOptions>(
  chart: T,
  patch: ChartDataPatch,
): T {
  const next: ChartDataOptions = { ...chart };
  if (chart.series && patch.coordinates?.length) {
    const series = [...chart.series];
    for (const edit of patch.coordinates) {
      const entry = series[edit.sourceIndex];
      if (entry) series[edit.sourceIndex] = editCoordinates(entry, edit);
    }
    next.series = series;
  }
  const previousCategories = chart.categories ?? [];
  const rowMap = patch.categories
    ? categoryRows(patch.categories, patch.categorySourceIndices)
    : undefined;
  if (patch.title !== undefined) {
    if (patch.title) next.title = chartTitleWithText(chart.title ?? "", patch.title);
    else delete next.title;
  }
  if (patch.categories)
    next.categories = patchCategories(previousCategories, patch.categories, rowMap);
  if (patch.series) {
    const previous = next.series ?? [];
    const nextSeries: ChartDataSeries[] = [];
    const previousIndices: (number | undefined)[] = [];
    const valuesLengths: number[] = [];
    const hasSourceIndices = patch.series.some((entry) => entry.sourceIndex !== undefined);
    let categoryIndex = 0;
    for (const [sourceIndex, entry] of previous.entries()) {
      if (!("values" in entry)) {
        nextSeries.push(entry);
        previousIndices.push(sourceIndex);
        continue;
      }
      const edited = hasSourceIndices
        ? patch.series.find((candidate) => candidate.sourceIndex === sourceIndex)
        : patch.series[categoryIndex];
      categoryIndex += 1;
      if (!edited) continue;
      valuesLengths.push(edited.values?.length ?? entry.values.length);
      nextSeries.push({
        ...entry,
        name: edited.name
          ? categoryWithText(entry.name, edited.name)
          : (entry.name ?? `Series ${categoryIndex + 1}`),
        values: edited.values
          ? edited.values.map((value, point) => {
              const updated = valueWithNumber(entry.values[point] ?? 0, value);
              if (typeof updated !== "object" || updated === null || !rowMap) return updated;
              const sourceIndex = rowMap.sourceAt(point);
              if (sourceIndex === undefined) return updated;
              const index = rowMap.targetAt(sourceIndex);
              return index === undefined ? null : { ...updated, index };
            })
          : [...entry.values],
      });
      previousIndices.push(sourceIndex);
    }
    const appended = hasSourceIndices
      ? patch.series.filter((entry) => entry.sourceIndex === undefined)
      : patch.series.slice(categoryIndex);
    for (const edited of appended) {
      valuesLengths.push(edited.values?.length ?? 0);
      nextSeries.push({
        name: edited.name || `Series ${categoryIndex + 1}`,
        values: (edited.values ?? []).map((value) => value),
      });
      previousIndices.push(undefined);
      categoryIndex += 1;
    }
    next.series = syncPointCounts(
      nextSeries,
      previous,
      previousIndices,
      patch.categories?.length,
      valuesLengths,
      rowMap,
    );
    if (patch.categories)
      syncCategorySources(next.series, previous, previousIndices, patch.categories, rowMap);
  }
  return { ...chart, ...next };
}
