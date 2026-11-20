import {
  colorOf,
  measureEmu,
  outlineOf,
  presetShapePaths,
  solidFillOf,
} from "@docen/core/geometry";
import { emuToPx, EMU_PER_PX } from "@docen/layout";
import type { SmartArtProjectionOptions } from "@docen/pptx";
import type { DataType } from "@office-open/core";
import type { GeometryGuide } from "@office-open/core";
import type { ShapePropertiesOptions, TextBodyOptions } from "@office-open/core/drawing";
import type {
  ConnectorOptions,
  DrawingAnchorOptions,
  PictureOptions,
  ShapeOptions,
  SheetBackgroundImageOptions,
  WorksheetOptions,
} from "@office-open/xlsx";

interface SmartArtTransform {
  sx: number;
  sy: number;
  dx: number;
  dy: number;
}

type WorksheetSmartArtOptions = NonNullable<WorksheetOptions["smartArts"]>[number];
type WorksheetGroupOptions = NonNullable<WorksheetOptions["groups"]>[number];
type WorksheetGroupChildGroup = NonNullable<WorksheetGroupOptions["groups"]>[number];
type WorksheetGroup = WorksheetGroupOptions | WorksheetGroupChildGroup;
type WorksheetGroupShapeOptions = NonNullable<WorksheetGroupOptions["shapes"]>[number];
type WorksheetGroupConnectorOptions = NonNullable<WorksheetGroupOptions["connectors"]>[number];
type WorksheetGroupImageOptions = NonNullable<WorksheetGroupOptions["images"]>[number];
type WorksheetGroupChild =
  | { kind: "shape"; id: number | undefined; options: WorksheetGroupShapeOptions }
  | { kind: "connector"; id: number | undefined; options: WorksheetGroupConnectorOptions }
  | { kind: "image"; id: number | undefined; options: WorksheetGroupImageOptions }
  | { kind: "group"; id: number | undefined; options: WorksheetGroupChildGroup };

export interface WorksheetDrawingMetrics {
  originX?: number;
  originY?: number;
  columnX: (column: number) => number;
  columnWidth: (column: number) => number;
  rowY: (row: number) => number;
  rowHeight: (row: number) => number;
}

export interface WorksheetDrawingBox {
  x: number;
  y: number;
  width: number;
  height: number;
}

export function worksheetDrawingIntersectsViewport(
  box: WorksheetDrawingBox,
  width: number,
  height: number,
): boolean {
  return box.x <= width && box.x + box.width >= 0 && box.y <= height && box.y + box.height >= 0;
}

export interface WorksheetShapeVisual {
  kind: "shape" | "connector";
  x: number;
  y: number;
  width: number;
  height: number;
  preset?: string;
  path?: string;
  fill?: string;
  line?: {
    color?: string;
    width: number;
    dash?: string;
    cap?: "round" | "square" | "flat";
    join?: "round" | "bevel" | "miter";
    headEnd?: { type: string; px: number };
    tailEnd?: { type: string; px: number };
  };
  text?: string;
  rotation?: number;
  flipHorizontal?: boolean;
  flipVertical?: boolean;
}

export interface WorksheetPictureVisual {
  kind: "picture";
  x: number;
  y: number;
  width: number;
  height: number;
  source?: string;
  rotation?: number;
  flipHorizontal?: boolean;
  flipVertical?: boolean;
}

export type WorksheetDrawingVisual = WorksheetShapeVisual | WorksheetPictureVisual;

function offsetOf(value: number | string | undefined): number {
  return emuToPx(measureEmu(value) ?? 0);
}

function base64Of(bytes: Uint8Array): string {
  let binary = "";
  for (let index = 0; index < bytes.length; index += 0x8000)
    binary += String.fromCharCode(...bytes.subarray(index, index + 0x8000));
  return btoa(binary);
}

function textOf(body: TextBodyOptions | undefined): string | undefined {
  if (!body) return undefined;
  if (body.text !== undefined) return body.text;
  const text = (body.paragraphs ?? [])
    .map((paragraph) => {
      if (typeof paragraph === "string") return paragraph;
      if (paragraph.text !== undefined) return paragraph.text;
      return (paragraph.children ?? [])
        .map((child) =>
          typeof child === "string"
            ? child
            : "text" in child && typeof child.text === "string"
              ? child.text
              : "",
        )
        .join("");
    })
    .join("\n");
  return text || undefined;
}

function presetOf(properties: ShapePropertiesOptions | undefined): string | undefined {
  const geometry = properties?.geometry;
  return typeof geometry === "string" ? geometry : geometry?.preset;
}

function lineOf(properties: ShapePropertiesOptions | undefined): WorksheetShapeVisual["line"] {
  const outline = properties?.outline;
  if (!outline || outline.type === "noFill" || outline.width === undefined) return undefined;
  const width = measureEmu(outline.width);
  if (width === undefined || width <= 0) return undefined;
  const line = outlineOf({ ...outline, width });
  if (!line || line.px <= 0) return undefined;
  const color = line.color ?? colorOf(outline.color);
  return {
    width: line.px,
    ...(color ? { color: color.replace(/^#/, "") } : {}),
    ...(line.dash ? { dash: line.dash } : {}),
    ...(line.cap ? { cap: line.cap } : {}),
    ...(line.join ? { join: line.join } : {}),
    ...(line.headEnd ? { headEnd: line.headEnd } : {}),
    ...(line.tailEnd ? { tailEnd: line.tailEnd } : {}),
  };
}

function shapeVisualOf(
  shape: Pick<ShapeOptions, "properties" | "textBody">,
  box: WorksheetDrawingBox,
): WorksheetShapeVisual {
  const properties = shape.properties;
  const preset = presetOf(properties);
  const color = solidFillOf(properties?.fill);
  const line = lineOf(properties);
  const text = textOf(shape.textBody);
  const geometry = properties?.geometry;
  const adjustmentValues: readonly GeometryGuide[] | undefined =
    geometry && typeof geometry === "object" ? geometry.adjustmentValues : undefined;
  const path =
    preset && preset !== "rect" && preset !== "roundRect" && preset !== "ellipse"
      ? presetShapePaths(preset, box.width, box.height, adjustmentValues)
          ?.map((part) => part.d)
          .join(" ")
      : undefined;
  return {
    kind: "shape",
    ...box,
    ...(preset ? { preset } : {}),
    ...(path ? { path } : {}),
    ...(color ? { fill: color.replace(/^#/, "") } : {}),
    ...(line ? { line } : {}),
    ...(text ? { text } : {}),
    ...(properties?.rotation ? { rotation: properties.rotation } : {}),
    ...(properties?.flipHorizontal ? { flipHorizontal: true } : {}),
    ...(properties?.flipVertical ? { flipVertical: true } : {}),
  };
}

interface DrawingPoint {
  x: number;
  y: number;
}

interface DrawingMatrix {
  a: number;
  b: number;
  c: number;
  d: number;
  e: number;
  f: number;
}

function multiplyMatrix(left: DrawingMatrix, right: DrawingMatrix): DrawingMatrix {
  return {
    a: left.a * right.a + left.c * right.b,
    b: left.b * right.a + left.d * right.b,
    c: left.a * right.c + left.c * right.d,
    d: left.b * right.c + left.d * right.d,
    e: left.a * right.e + left.c * right.f + left.e,
    f: left.b * right.e + left.d * right.f + left.f,
  };
}

function mapPoint(matrix: DrawingMatrix, point: DrawingPoint): DrawingPoint {
  return {
    x: matrix.a * point.x + matrix.c * point.y + matrix.e,
    y: matrix.b * point.x + matrix.d * point.y + matrix.f,
  };
}

function rotationMatrix(angle: number, center: DrawingPoint): DrawingMatrix {
  const radians = (angle * Math.PI) / 180;
  const cosine = Math.cos(radians);
  const sine = Math.sin(radians);
  return {
    a: cosine,
    b: sine,
    c: -sine,
    d: cosine,
    e: center.x - cosine * center.x + sine * center.y,
    f: center.y - sine * center.x - cosine * center.y,
  };
}

function mirrorMatrix(horizontal: boolean, vertical: boolean, center: DrawingPoint): DrawingMatrix {
  const scaleX = horizontal ? -1 : 1;
  const scaleY = vertical ? -1 : 1;
  return {
    a: scaleX,
    b: 0,
    c: 0,
    d: scaleY,
    e: center.x * (1 - scaleX),
    f: center.y * (1 - scaleY),
  };
}

function identityMatrix(): DrawingMatrix {
  return { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };
}

function transformedBox(
  matrix: DrawingMatrix,
  source: WorksheetDrawingBox,
  properties: ShapePropertiesOptions | undefined,
): WorksheetShapeVisual {
  const topLeft = mapPoint(matrix, { x: source.x, y: source.y });
  const right = mapPoint(matrix, { x: source.x + source.width, y: source.y });
  const bottom = mapPoint(matrix, { x: source.x, y: source.y + source.height });
  const center = mapPoint(matrix, {
    x: source.x + source.width / 2,
    y: source.y + source.height / 2,
  });
  const width = Math.hypot(right.x - topLeft.x, right.y - topLeft.y);
  const height = Math.hypot(bottom.x - topLeft.x, bottom.y - topLeft.y);
  return {
    kind: "shape",
    x: center.x - width / 2,
    y: center.y - height / 2,
    width,
    height,
    ...(properties?.rotation !== undefined
      ? {
          rotation:
            (Math.atan2(right.y - topLeft.y, right.x - topLeft.x) * 180) / Math.PI +
            properties.rotation,
        }
      : { rotation: (Math.atan2(right.y - topLeft.y, right.x - topLeft.x) * 180) / Math.PI }),
  };
}

function groupFrameOf(
  group: WorksheetGroupChildGroup,
  fallback: WorksheetDrawingBox,
): WorksheetDrawingBox {
  const properties = group.properties;
  return {
    x: offsetOf(properties.x),
    y: offsetOf(properties.y),
    width: offsetOf(properties.width) || offsetOf(properties.childExtentWidth) || fallback.width,
    height:
      offsetOf(properties.height) || offsetOf(properties.childExtentHeight) || fallback.height,
  };
}

function groupMatrixOf(
  group: WorksheetGroup,
  frame: WorksheetDrawingBox,
  parent: DrawingMatrix,
): DrawingMatrix {
  const properties = group.properties;
  const childOffsetX = offsetOf(properties.childOffsetX);
  const childOffsetY = offsetOf(properties.childOffsetY);
  const childWidth = Math.max(offsetOf(properties.childExtentWidth) || frame.width, 1);
  const childHeight = Math.max(offsetOf(properties.childExtentHeight) || frame.height, 1);
  const childTransform = {
    a: frame.width / childWidth,
    b: 0,
    c: 0,
    d: frame.height / childHeight,
    e: frame.x - childOffsetX * (frame.width / childWidth),
    f: frame.y - childOffsetY * (frame.height / childHeight),
  };
  const center = { x: frame.x + frame.width / 2, y: frame.y + frame.height / 2 };
  const mirrored = mirrorMatrix(
    properties.flipHorizontal === true,
    properties.flipVertical === true,
    center,
  );
  const rotated = rotationMatrix(properties.rotation ?? 0, center);
  return multiplyMatrix(parent, multiplyMatrix(rotated, multiplyMatrix(mirrored, childTransform)));
}

function childBoxOf(
  child: { properties?: ShapePropertiesOptions },
  group: WorksheetGroup,
): WorksheetDrawingBox {
  const properties = group.properties;
  const fallbackWidth = offsetOf(properties.childExtentWidth) || offsetOf(properties.width);
  const fallbackHeight = offsetOf(properties.childExtentHeight) || offsetOf(properties.height);
  return {
    x: offsetOf(child.properties?.x),
    y: offsetOf(child.properties?.y),
    width: offsetOf(child.properties?.width) || fallbackWidth,
    height: offsetOf(child.properties?.height) || fallbackHeight,
  };
}

function orderedGroupChildren(group: WorksheetGroup): WorksheetGroupChild[] {
  const children: WorksheetGroupChild[] = [
    ...(group.images ?? []).map((options) => ({
      kind: "image" as const,
      id: options.shapeId,
      options,
    })),
    ...(group.shapes ?? []).map((options) => ({
      kind: "shape" as const,
      id: options.shapeId,
      options,
    })),
    ...(group.connectors ?? []).map((options) => ({
      kind: "connector" as const,
      id: options.shapeId,
      options,
    })),
    ...(group.groups ?? []).map((options) => ({
      kind: "group" as const,
      id: options.shapeId,
      options,
    })),
  ];
  const order = new Map((group.childOrder ?? []).map((id, index) => [id, index]));
  return children.sort((left, right) => {
    const leftOrder = left.id === undefined ? undefined : order.get(left.id);
    const rightOrder = right.id === undefined ? undefined : order.get(right.id);
    return leftOrder !== undefined && rightOrder !== undefined ? leftOrder - rightOrder : 0;
  });
}

function groupVisualsOf(
  group: WorksheetGroupOptions,
  metrics: WorksheetDrawingMetrics,
): WorksheetDrawingVisual[] {
  const anchor = worksheetDrawingBoxOf(group, metrics);
  return groupVisualsInSpace(group, anchor, identityMatrix());
}

function groupVisualsInSpace(
  group: WorksheetGroup,
  anchor: WorksheetDrawingBox,
  parent: DrawingMatrix,
): WorksheetDrawingVisual[] {
  const anchored = "col" in group;
  const frame = anchored ? anchor : groupFrameOf(group, anchor);
  const matrix = groupMatrixOf(group, frame, parent);
  const visuals: WorksheetDrawingVisual[] = [];
  for (const child of orderedGroupChildren(group as WorksheetGroupOptions)) {
    if (child.kind === "group") {
      const childFrame = groupFrameOf(child.options, childBoxOf(child.options, group));
      visuals.push(...groupVisualsInSpace(child.options, childFrame, matrix));
      continue;
    }
    const box = childBoxOf(child.options, group);
    if (child.kind === "image") {
      const transformed = transformedBox(matrix, box, child.options.properties);
      const source = worksheetPictureSourceOf(child.options);
      visuals.push({
        kind: "picture",
        x: transformed.x,
        y: transformed.y,
        width: transformed.width,
        height: transformed.height,
        ...(source ? { source } : {}),
        ...(transformed.rotation ? { rotation: transformed.rotation } : {}),
        ...(child.options.properties?.flipHorizontal ? { flipHorizontal: true } : {}),
        ...(child.options.properties?.flipVertical ? { flipVertical: true } : {}),
      });
      continue;
    }
    const visual = transformedBox(matrix, box, child.options.properties);
    const source = shapeVisualOf(child.options, box);
    visuals.push({
      ...source,
      ...(child.kind === "connector" ? { kind: "connector" as const } : {}),
      x: visual.x,
      y: visual.y,
      width: visual.width,
      height: visual.height,
      ...(visual.rotation ? { rotation: visual.rotation } : {}),
      ...(child.options.properties?.flipHorizontal !== undefined
        ? { flipHorizontal: child.options.properties.flipHorizontal }
        : {}),
      ...(child.options.properties?.flipVertical !== undefined
        ? { flipVertical: child.options.properties.flipVertical }
        : {}),
    });
  }
  return visuals;
}

export function worksheetShapeVisualOf(
  shape: ShapeOptions,
  metrics: WorksheetDrawingMetrics,
): WorksheetShapeVisual {
  return shapeVisualOf(shape, worksheetDrawingBoxOf(shape, metrics));
}

export function worksheetConnectorVisualOf(
  connector: ConnectorOptions,
  metrics: WorksheetDrawingMetrics,
): WorksheetShapeVisual {
  const box = worksheetDrawingBoxOf(connector, metrics);
  const properties = connector.properties;
  const outline = lineOf(properties);
  return {
    kind: "connector",
    ...box,
    ...(outline ? { line: outline } : {}),
    ...(properties.rotation ? { rotation: properties.rotation } : {}),
  };
}

export function worksheetGroupVisualsOf(
  group: WorksheetGroupOptions,
  metrics: WorksheetDrawingMetrics,
): WorksheetDrawingVisual[] {
  return groupVisualsOf(group, metrics);
}

function mediaSourceOf(data: DataType | undefined, type: string | undefined): string | undefined {
  const mime =
    type?.toLowerCase() === "jpg"
      ? "image/jpeg"
      : type?.toLowerCase() === "png"
        ? "image/png"
        : type?.toLowerCase() === "gif"
          ? "image/gif"
          : type?.toLowerCase() === "webp"
            ? "image/webp"
            : undefined;
  if (!mime) return undefined;
  if (typeof data === "string")
    return data.startsWith("data:") ? data : `data:${mime};base64,${data}`;
  if (data instanceof Uint8Array) return `data:${mime};base64,${base64Of(data)}`;
  if (data instanceof ArrayBuffer) return `data:${mime};base64,${base64Of(new Uint8Array(data))}`;
  if (ArrayBuffer.isView(data))
    return `data:${mime};base64,${base64Of(new Uint8Array(data.buffer, data.byteOffset, data.byteLength))}`;
  if (Array.isArray(data) && data.every((value) => typeof value === "number"))
    return `data:${mime};base64,${base64Of(new Uint8Array(data))}`;
  return undefined;
}

export function worksheetDrawingBoxOf(
  picture: DrawingAnchorOptions,
  metrics: WorksheetDrawingMetrics,
): WorksheetDrawingBox {
  const column = Math.max(1, picture.col);
  const row = Math.max(1, picture.row);
  const x =
    picture.anchorType === "absolute" && picture.absoluteX !== undefined
      ? (metrics.originX ?? 0) + offsetOf(picture.absoluteX)
      : metrics.columnX(column) + offsetOf(picture.colOffset);
  const y =
    picture.anchorType === "absolute" && picture.absoluteY !== undefined
      ? (metrics.originY ?? 0) + offsetOf(picture.absoluteY)
      : metrics.rowY(row) + offsetOf(picture.rowOffset);
  const right =
    picture.toCol === undefined
      ? undefined
      : metrics.columnX(Math.max(1, picture.toCol)) + offsetOf(picture.toColOffset);
  const bottom =
    picture.toRow === undefined
      ? undefined
      : metrics.rowY(Math.max(1, picture.toRow)) + offsetOf(picture.toRowOffset);
  const width =
    right === undefined
      ? offsetOf(picture.extentCx) || metrics.columnWidth(column)
      : Math.max(0, right - x);
  const height =
    bottom === undefined
      ? offsetOf(picture.extentCy) || metrics.rowHeight(row)
      : Math.max(0, bottom - y);
  return { x, y, width, height };
}

export function worksheetPictureSourceOf(
  picture: PictureOptions | WorksheetGroupImageOptions,
): string | undefined {
  if ("sourceUrl" in picture && picture.sourceUrl) return picture.sourceUrl;
  const data = "data" in picture ? picture.data : undefined;
  const type = "type" in picture ? picture.type : undefined;
  return data === undefined ? undefined : mediaSourceOf(data, type);
}

export function worksheetBackgroundSourceOf(
  background: SheetBackgroundImageOptions,
): string | undefined {
  return mediaSourceOf(background.data, background.type);
}

export function worksheetSmartArtMemberOf<T>(
  smartArt: WorksheetSmartArtOptions,
  metrics: WorksheetDrawingMetrics,
  project: (
    smartArt: SmartArtProjectionOptions,
    transform: SmartArtTransform,
    childPath: undefined,
  ) => T,
): T {
  const box = worksheetDrawingBoxOf(smartArt, metrics);
  const projection: SmartArtProjectionOptions = {
    x: box.x * EMU_PER_PX,
    y: box.y * EMU_PER_PX,
    width: box.width * EMU_PER_PX,
    height: box.height * EMU_PER_PX,
    nodes: smartArt.nodes,
    ...(smartArt.dataModel ? { dataModel: smartArt.dataModel } : {}),
    ...(smartArt.layout ? { layout: smartArt.layout } : {}),
    ...(smartArt.style ? { style: smartArt.style } : {}),
    ...(smartArt.color ? { color: smartArt.color } : {}),
    ...(smartArt.raw ? { raw: smartArt.raw } : {}),
  };
  return project(projection, { sx: 1, sy: 1, dx: 0, dy: 0 }, undefined);
}
