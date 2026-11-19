import type { LayoutDrawingMember } from "@docen/layout";
import { Group, Path as LeaferPath, Rect, Text, type IGroup } from "leafer-ui";

type ChartExMember = Extract<LayoutDrawingMember, { kind: "chartEx" }>;
type Rec = Record<string, unknown>;

const ACCENTS = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];
const AXIS_TEXT = "#595959";
const GRID_LINE = "#D9D9D9";
const AXIS_LINE = "#000000";
const LABEL_PX = 12;
const TITLE_PX = 18;

interface ChartExSeries {
  record: Rec;
  layout: string;
  name: string | undefined;
  categories: Array<string | undefined>;
  values: Array<number | undefined>;
  metrics: Array<Array<number | undefined>>;
  subtotals: number[];
}

interface ChartExAxis {
  record: Rec;
  kind: "category" | "value";
  minimum: number | undefined;
  maximum: number | undefined;
  majorUnit: number | undefined;
}

interface ChartExModel {
  title: string | undefined;
  titleSizePx: number | undefined;
  legend: boolean;
  legendPosition: "left" | "right" | "top" | "bottom";
  series: ChartExSeries[];
  axes: ChartExAxis[];
}

interface PlotBox {
  x: number;
  y: number;
  width: number;
  height: number;
}

function isRecord(value: unknown): value is Rec {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function records(value: unknown): Rec[] {
  return Array.isArray(value) ? value.filter(isRecord) : [];
}

function number(value: unknown): number | undefined {
  if (typeof value === "number") return Number.isFinite(value) ? value : undefined;
  if (typeof value !== "string" || value.trim() === "") return undefined;
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : undefined;
}

function text(value: unknown): string | undefined {
  if (typeof value === "string") return value || undefined;
  if (!isRecord(value)) return undefined;
  if (typeof value.text === "string") return value.text || undefined;
  if (!Array.isArray(value.paragraphs)) return undefined;
  const joined = value.paragraphs
    .map((paragraph) => {
      if (!isRecord(paragraph) || !Array.isArray(paragraph.children)) return "";
      return paragraph.children.map((child) => text(child) ?? "").join("");
    })
    .join("");
  return joined || undefined;
}

function chartText(value: unknown): string | undefined {
  if (!isRecord(value)) return undefined;
  if (typeof value.value === "string") return value.value || undefined;
  return text(value.rich);
}

function fontSizes(value: unknown): number[] {
  if (!isRecord(value) || !Array.isArray(value.paragraphs)) return [];
  return value.paragraphs.flatMap((paragraph) => {
    if (!isRecord(paragraph)) return [];
    const properties = isRecord(paragraph.properties) ? paragraph.properties : undefined;
    const defaults = isRecord(properties?.defaultRunProperties)
      ? properties.defaultRunProperties
      : undefined;
    const declared = number(defaults?.size);
    const sizes = declared == null ? [] : [declared];
    const runs = Array.isArray(paragraph.children) ? paragraph.children : [];
    for (const run of runs) {
      const size = number(isRecord(run) ? run.size : undefined);
      if (size != null) sizes.push(size);
    }
    return sizes;
  });
}

function pointsOf(level: unknown, pointCount: number): Array<string | number | undefined> {
  const values: Array<string | number | undefined> = Array.from(
    { length: pointCount },
    () => undefined,
  );
  for (const point of records(isRecord(level) ? level.points : undefined)) {
    const index = number(point.index) ?? values.findIndex((slot) => slot === undefined);
    if (index < 0 || index >= values.length) continue;
    values[index] = typeof point.value === "string" ? point.value : number(point.value);
  }
  return values;
}

function levelSize(level: unknown): number {
  return number(isRecord(level) ? level.pointCount : undefined) ?? 0;
}

function firstStringDimension(dimension: unknown): Array<string | undefined> {
  if (!isRecord(dimension) || !Array.isArray(dimension.levels)) return [];
  const levels = dimension.levels.filter(isRecord);
  const values = levels.map((level) => pointsOf(level, levelSize(level)));
  const count = Math.max(0, ...values.map((level) => level.length));
  return Array.from({ length: count }, (_, index) => {
    const labels = values
      .map((level) => level[index])
      .filter((value): value is string => typeof value === "string" && value !== "");
    return labels.length > 0 ? labels.join(" / ") : undefined;
  });
}

function numericLevels(dimension: unknown): Array<Array<number | undefined>> {
  if (!isRecord(dimension) || !Array.isArray(dimension.levels)) return [];
  return dimension.levels
    .filter(isRecord)
    .map((level) => pointsOf(level, levelSize(level)).map((value) => number(value)));
}

function dataById(chartData: unknown, dataId: number | undefined): Rec | undefined {
  const data = records(isRecord(chartData) ? chartData.data : undefined);
  const selected = dataId == null ? data[0] : data.find((item) => number(item.id) === dataId);
  return selected ?? data[0];
}

function axisOf(record: Rec): ChartExAxis {
  const scaling = isRecord(record.scaling) ? record.scaling : undefined;
  const kind = scaling?.kind === "value" ? "value" : "category";
  return {
    record,
    kind,
    minimum: number(scaling?.minimum),
    maximum: number(scaling?.maximum),
    majorUnit: number(scaling?.majorUnit),
  };
}

function readSeries(chartData: unknown, record: Rec): ChartExSeries | undefined {
  const dataId = number(record.dataId);
  const data = dataById(chartData, dataId);
  const dimensions = records(data?.dimensions);
  const categoryDimension =
    dimensions.find((item) => item.type === "category") ??
    dimensions.find((item) => item.type === "entityId");
  const numericDimensions = dimensions.filter(
    (item) => typeof item.type === "string" && item.type !== "category" && item.type !== "entityId",
  );
  const valueDimension =
    numericDimensions.find((item) => item.type === "val") ?? numericDimensions[0];
  const metrics = numericDimensions.flatMap(numericLevels);
  const valueMetrics = valueDimension == null ? [] : numericLevels(valueDimension);
  const values = valueMetrics[0] ?? [];
  if (
    values.length === 0 &&
    metrics.length === 0 &&
    !isRecord(record.text) &&
    record.layout !== "regionMap"
  )
    return undefined;
  const layoutProperties = isRecord(record.layoutProperties) ? record.layoutProperties : undefined;
  return {
    record,
    layout: typeof record.layout === "string" ? record.layout : "",
    name: chartText(record.text),
    categories: firstStringDimension(categoryDimension),
    values,
    metrics: metrics.length > 0 ? metrics : valueMetrics,
    subtotals: Array.isArray(layoutProperties?.subtotals)
      ? layoutProperties.subtotals.filter((value): value is number => typeof value === "number")
      : [],
  };
}

function readModel(chartEx: Rec): ChartExModel | undefined {
  const chart = isRecord(chartEx.chart) ? chartEx.chart : undefined;
  const chartData = chartEx.chartData ?? chartEx.chartDataIntentionallyChanged;
  const plotArea = isRecord(chart?.plotArea) ? chart.plotArea : undefined;
  const region = isRecord(plotArea?.region) ? plotArea.region : undefined;
  const series = records(region?.series)
    .map((record) => readSeries(chartData, record))
    .filter((series): series is ChartExSeries => series !== undefined);
  if (!chart || series.length === 0) return undefined;
  const title = isRecord(chart.title) ? chart.title : undefined;
  const legend = isRecord(chart.legend) ? chart.legend : undefined;
  const titleSizes = fontSizes(title?.textProperties);
  const legendPosition = legend?.position;
  return {
    title: chartText(title?.text) ?? (title ? "" : undefined),
    titleSizePx: titleSizes.length > 0 ? (Math.max(...titleSizes) * 4) / 3 : undefined,
    legend: legend !== undefined,
    legendPosition:
      legendPosition === "left" || legendPosition === "right" || legendPosition === "bottom"
        ? legendPosition
        : "top",
    series,
    axes: records(plotArea?.axes).map(axisOf),
  };
}

function solidFillOf(shapeProperties: unknown, fallback: string): string {
  const fill = isRecord(shapeProperties) ? shapeProperties.fill : undefined;
  if (!isRecord(fill) || fill.type !== "solid") return fallback;
  const color = isRecord(fill.color) ? fill.color.hex : fill.color;
  return typeof color === "string" ? color.replace("#", "").toUpperCase() : fallback;
}

function solidFillOrWhite(shapeProperties: unknown): string {
  const fill = isRecord(shapeProperties) ? shapeProperties.fill : undefined;
  if (!isRecord(fill) || fill.type !== "solid") return "FFFFFF";
  const color = isRecord(fill.color) ? fill.color.hex : fill.color;
  return typeof color === "string" ? color.replace("#", "").toUpperCase() : "FFFFFF";
}

function pointFillOf(series: ChartExSeries, index: number, point: number): string {
  const points = records(series.record.dataPoints);
  const selected = points.find((item) => number(item.index) === point);
  return solidFillOf(
    selected?.shapeProperties ?? series.record.shapeProperties,
    ACCENTS[index % ACCENTS.length]!,
  );
}

function segment(
  tree: IGroup,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  color = AXIS_LINE,
  width = 1,
): void {
  if (x1 === x2 && y1 === y2) return;
  tree.add(
    new LeaferPath({
      path: `M ${x1} ${y1} L ${x2} ${y2}`,
      stroke: color,
      strokeWidth: width,
    }),
  );
}

function label(
  tree: IGroup,
  value: string,
  x: number,
  y: number,
  fontSize = LABEL_PX,
  align: "left" | "center" | "right" = "left",
): void {
  const width = Math.max(12, value.length * fontSize * 0.65);
  const xValue = align === "center" ? x - width / 2 : align === "right" ? x - width : x;
  tree.add(
    new Text({
      x: xValue,
      y: y - fontSize / 2,
      width,
      height: fontSize + 4,
      text: value,
      fontSize,
      fill: AXIS_TEXT,
      verticalAlign: "middle",
      overflow: "ellipsis",
    }),
  );
}

function categoryCount(series: ChartExSeries[]): number {
  return Math.max(1, ...series.map((item) => Math.max(item.categories.length, item.values.length)));
}

function numeric(values: Array<number | undefined>): number[] {
  return values.filter((value): value is number => value != null);
}

function boundsOf(values: number[], axis: ChartExAxis | undefined): { min: number; max: number } {
  const minimum = Math.min(0, ...values);
  const maximum = Math.max(0, ...values);
  const padding =
    maximum === minimum ? Math.max(1, Math.abs(maximum) * 0.1) : (maximum - minimum) * 0.08;
  return {
    min: axis?.minimum ?? minimum - padding,
    max: axis?.maximum ?? maximum + padding,
  };
}

function paintValueAxis(
  tree: IGroup,
  plot: PlotBox,
  axis: ChartExAxis | undefined,
  bounds: { min: number; max: number },
): void {
  if (axis?.record.hidden === true) {
    const baseline =
      plot.y + plot.height - ((0 - bounds.min) / (bounds.max - bounds.min)) * plot.height;
    segment(tree, plot.x, baseline, plot.x + plot.width, baseline);
    return;
  }
  const step =
    axis?.majorUnit != null && axis.majorUnit > 0
      ? axis.majorUnit
      : Math.max((bounds.max - bounds.min) / 4, 1);
  const toY = (value: number): number =>
    plot.y + plot.height - ((value - bounds.min) / (bounds.max - bounds.min)) * plot.height;
  for (let value = bounds.min; value <= bounds.max + step / 2; value += step) {
    const y = toY(value);
    if (axis?.record.majorGridlines !== undefined) {
      segment(tree, plot.x, y, plot.x + plot.width, y, GRID_LINE);
    }
    label(tree, String(Math.round(value * 100) / 100), plot.x - 6, y, LABEL_PX - 1, "right");
  }
  const baseline = toY(Math.max(bounds.min, Math.min(0, bounds.max)));
  segment(tree, plot.x, baseline, plot.x + plot.width, baseline);
  segment(tree, plot.x, plot.y, plot.x, plot.y + plot.height);
}

function paintCategoryLabels(tree: IGroup, model: ChartExModel, plot: PlotBox): void {
  const count = categoryCount(model.series);
  const band = plot.width / count;
  for (let index = 0; index < count; index++) {
    const name = model.series[0]?.categories[index] ?? String(index + 1);
    label(
      tree,
      name,
      plot.x + (index + 0.5) * band,
      plot.y + plot.height + 10,
      LABEL_PX - 1,
      "center",
    );
  }
}

function paintColumns(
  tree: IGroup,
  model: ChartExModel,
  plot: PlotBox,
  bounds: { min: number; max: number },
  waterfall = false,
): void {
  const count = categoryCount(model.series);
  const band = plot.width / count;
  const seriesCount = waterfall ? 1 : Math.max(model.series.length, 1);
  const width = (band * 0.64) / seriesCount;
  const toY = (value: number): number =>
    plot.y + plot.height - ((value - bounds.min) / (bounds.max - bounds.min)) * plot.height;
  model.series.forEach((series, seriesIndex) => {
    let cumulative = 0;
    series.values.forEach((value, index) => {
      if (value == null) return;
      const subtotal = series.subtotals.includes(index);
      const start = waterfall && !subtotal ? cumulative : Math.min(0, value);
      const end = waterfall ? (subtotal ? value : cumulative + value) : value;
      cumulative = waterfall ? end : cumulative;
      const x = plot.x + index * band + band * 0.18 + seriesIndex * width;
      const y = Math.min(toY(start), toY(end));
      const height = Math.abs(toY(end) - toY(start));
      tree.add(
        new Rect({
          x,
          y,
          width,
          height: Math.max(1, height),
          fill: `#${pointFillOf(series, seriesIndex, index)}`,
        }),
      );
    });
  });
}

function paintPareto(
  tree: IGroup,
  model: ChartExModel,
  plot: PlotBox,
  bounds: { min: number; max: number },
): void {
  const series = model.series[0];
  if (!series) return;
  const sorted = [...series.values]
    .map((value, index) => ({ value, category: series.categories[index] }))
    .sort((left, right) => (right.value ?? 0) - (left.value ?? 0));
  const paretoSeries = {
    ...series,
    values: sorted.map((point) => point.value),
    categories: sorted.map((point) => point.category),
  };
  paintColumns(tree, { ...model, series: [paretoSeries] }, plot, bounds);
  const values = paretoSeries.values.map((value) => Math.max(0, value ?? 0));
  const total = values.reduce((sum, value) => sum + value, 0);
  if (total <= 0) return;
  const count = categoryCount([paretoSeries]);
  const points: string[] = [];
  let cumulative = 0;
  values.forEach((value, index) => {
    cumulative += value;
    const x = plot.x + (index + 0.5) * (plot.width / count);
    const y = plot.y + plot.height * (1 - cumulative / total);
    points.push(`${points.length === 0 ? "M" : "L"} ${x} ${y}`);
    tree.add(new Rect({ x: x - 3, y: y - 3, width: 6, height: 6, fill: "#C00000" }));
  });
  if (points.length > 1)
    tree.add(new LeaferPath({ path: points.join(" "), stroke: "#C00000", strokeWidth: 2 }));
}

function paintBoxes(
  tree: IGroup,
  series: ChartExSeries,
  seriesIndex: number,
  plot: PlotBox,
  bounds: { min: number; max: number },
): void {
  const count = categoryCount([series]);
  const band = plot.width / count;
  const toY = (value: number): number =>
    plot.y + plot.height - ((value - bounds.min) / (bounds.max - bounds.min)) * plot.height;
  for (let index = 0; index < count; index++) {
    const slots = series.metrics
      .map((metric) => metric[index])
      .filter((value): value is number => value != null);
    const values = slots.length >= 5 ? slots.slice(0, 5) : numeric(series.metrics.flat());
    if (values.length === 0) continue;
    const ordered = [...values].sort((left, right) => left - right);
    const minimum = ordered[0]!;
    const lower = ordered[Math.floor(ordered.length * 0.25)]!;
    const middle = ordered[Math.floor(ordered.length * 0.5)]!;
    const upper = ordered[Math.floor(ordered.length * 0.75)]!;
    const maximum = ordered[ordered.length - 1]!;
    const x = plot.x + index * band + band * 0.25;
    const width = band * 0.5;
    const fill = `#${pointFillOf(series, seriesIndex, index)}`;
    segment(tree, x + width / 2, toY(minimum), x + width / 2, toY(maximum), fill);
    tree.add(
      new Rect({
        x,
        y: Math.min(toY(upper), toY(lower)),
        width,
        height: Math.max(1, Math.abs(toY(lower) - toY(upper))),
        fill,
        opacity: 0.7,
      }),
    );
    segment(tree, x, toY(middle), x + width, toY(middle), "#FFFFFF", 1.5);
  }
}

function paintFunnel(tree: IGroup, series: ChartExSeries, plot: PlotBox): void {
  const maximum = Math.max(...numeric(series.values).map(Math.abs), 1);
  const band = plot.height / Math.max(1, series.values.length);
  series.values.forEach((value, index) => {
    if (value == null) return;
    const width = plot.width * (Math.abs(value) / maximum);
    const y = plot.y + index * band;
    const nextValue = Math.abs(series.values[index + 1] ?? value);
    const next = (nextValue / maximum) * plot.width;
    tree.add(
      new LeaferPath({
        path:
          `M ${plot.x + (plot.width - width) / 2} ${y}` +
          ` L ${plot.x + (plot.width + width) / 2} ${y}` +
          ` L ${plot.x + (plot.width + next) / 2} ${y + band}` +
          ` L ${plot.x + (plot.width - next) / 2} ${y + band} Z`,
        fill: `#${pointFillOf(series, 0, index)}`,
      }),
    );
    label(
      tree,
      series.categories[index] ?? String(value),
      plot.x + plot.width / 2,
      y + band / 2,
      LABEL_PX - 1,
      "center",
    );
  });
}

function paintTiles(tree: IGroup, series: ChartExSeries, plot: PlotBox, sunburst: boolean): void {
  const values = series.values.map((value) => Math.abs(value ?? 0));
  const total = values.reduce((sum, value) => sum + value, 0);
  if (total <= 0) return;
  let x = plot.x;
  for (const [index, value] of values.entries()) {
    const width = sunburst ? plot.width : (value / total) * plot.width;
    const height = sunburst ? (value / total) * plot.height : plot.height;
    const tileX = sunburst ? plot.x : x;
    tree.add(
      new Rect({
        x: tileX,
        y: plot.y,
        width,
        height,
        fill: `#${pointFillOf(series, 0, index)}`,
        stroke: "#FFFFFF",
        strokeWidth: 1,
      }),
    );
    const name = series.categories[index];
    if (name) label(tree, name, tileX + width / 2, plot.y + height / 2, LABEL_PX - 1, "center");
    if (!sunburst) x += width;
  }
}

function paintRegionMap(tree: IGroup, series: ChartExSeries, plot: PlotBox): void {
  const layoutProperties = isRecord(series.record.layoutProperties)
    ? series.record.layoutProperties
    : undefined;
  const geography = isRecord(layoutProperties?.geography) ? layoutProperties.geography : undefined;
  label(tree, text(geography?.attribution) ?? "Region map", plot.x + 8, plot.y + plot.height - 8);
}

function paintSeries(tree: IGroup, model: ChartExModel, plot: PlotBox): void {
  const first = model.series[0]!;
  const cartesian = new Set(["boxWhisker", "clusteredColumn", "paretoLine", "waterfall"]);
  const values = numeric(model.series.flatMap((series) => series.values));
  if (!cartesian.has(first.layout) || values.length === 0) {
    if (first.layout === "funnel") paintFunnel(tree, first, plot);
    else if (first.layout === "treemap") paintTiles(tree, first, plot, false);
    else if (first.layout === "sunburst") paintTiles(tree, first, plot, true);
    else if (first.layout === "regionMap") paintRegionMap(tree, first, plot);
    return;
  }
  const verticalAxis = model.axes.find((axis) => axis.kind === "value");
  const bounds = boundsOf(values, verticalAxis);
  paintValueAxis(tree, plot, verticalAxis, bounds);
  paintCategoryLabels(tree, model, plot);
  if (first.layout === "paretoLine") paintPareto(tree, model, plot, bounds);
  else if (first.layout === "boxWhisker") paintBoxes(tree, first, 0, plot, bounds);
  else paintColumns(tree, model, plot, bounds, first.layout === "waterfall");
}

function paintFurniture(tree: IGroup, model: ChartExModel, member: ChartExMember): void {
  const titleHeight =
    model.title === undefined ? 6 : Math.max(TITLE_PX + 10, (model.titleSizePx ?? TITLE_PX) + 10);
  const legendHeight = model.legend ? 22 : 0;
  if (model.title)
    label(
      tree,
      model.title || "Chart",
      member.width / 2,
      titleHeight / 2,
      model.titleSizePx ?? TITLE_PX,
      "center",
    );
  if (model.legend) {
    const y = model.legendPosition === "top" ? titleHeight : member.height - legendHeight;
    const x =
      model.legendPosition === "left"
        ? 8
        : model.legendPosition === "right"
          ? member.width - 120
          : 0;
    model.series.forEach((series, index) => {
      const itemX = x + index * 110 + 8;
      tree.add(
        new Rect({
          x: itemX,
          y: y + 5,
          width: 12,
          height: 12,
          fill: `#${pointFillOf(series, index, 0)}`,
        }),
      );
      label(tree, series.name ?? `Series ${index + 1}`, itemX + 18, y + 11);
    });
  }
}

function plotBoxOf(model: ChartExModel, member: ChartExMember): PlotBox {
  const titleHeight =
    model.title === undefined ? 6 : Math.max(TITLE_PX + 10, (model.titleSizePx ?? TITLE_PX) + 10);
  const legendHeight = model.legend ? 22 : 0;
  return {
    x: 62,
    y: titleHeight + (model.legendPosition === "top" ? legendHeight : 0),
    width: member.width - 76,
    height:
      member.height -
      titleHeight -
      (model.legendPosition === "top" ? legendHeight : 0) -
      (model.legendPosition === "bottom" ? legendHeight : 14),
  };
}
export function paintChartExMember(tree: IGroup, member: ChartExMember): void {
  const model = readModel(isRecord(member.chartEx) ? member.chartEx : {});
  const frame = new Group({ x: member.x, y: member.y, width: member.width, height: member.height });
  frame.add(
    new Rect({
      width: member.width,
      height: member.height,
      fill: `#${solidFillOrWhite(isRecord(member.chartEx) ? member.chartEx.shapeProperties : undefined)}`,
    }),
  );
  if (!model) {
    frame.add(
      new Text({
        x: 8,
        y: member.height / 2 - 10,
        width: member.width - 16,
        text: "Chart",
        fontSize: 14,
        fill: AXIS_TEXT,
      }),
    );
    tree.add(frame);
    return;
  }
  const plot = plotBoxOf(model, member);
  paintFurniture(frame, model, member);
  paintSeries(frame, model, plot);
  tree.add(frame);
}
