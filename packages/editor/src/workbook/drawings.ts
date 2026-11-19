import { measureEmu } from "@docen/core/geometry";
import { emuToPx, EMU_PER_PX } from "@docen/layout";
import type { SmartArtProjectionOptions } from "@docen/pptx";
import type { DataType } from "@office-open/core";
import type {
  DrawingAnchorOptions,
  PictureOptions,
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

function offsetOf(value: number | string | undefined): number {
  return emuToPx(measureEmu(value) ?? 0);
}

function base64Of(bytes: Uint8Array): string {
  let binary = "";
  for (let index = 0; index < bytes.length; index += 0x8000)
    binary += String.fromCharCode(...bytes.subarray(index, index + 0x8000));
  return btoa(binary);
}

function mediaSourceOf(data: DataType, type: string): string | undefined {
  const mime =
    type.toLowerCase() === "jpg"
      ? "image/jpeg"
      : type.toLowerCase() === "png"
        ? "image/png"
        : type.toLowerCase() === "gif"
          ? "image/gif"
          : type.toLowerCase() === "webp"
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

export function worksheetPictureSourceOf(picture: PictureOptions): string | undefined {
  if (picture.sourceUrl) return picture.sourceUrl;
  return picture.data === undefined ? undefined : mediaSourceOf(picture.data, picture.type);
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
