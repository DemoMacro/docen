// Picture (p:pic) projection: data shapes to data URLs, source-rectangle
// crops to fractions, plus the outline/shadow dressing.

import { outerShadowOf } from "@docen/core/geometry";
import type { LayoutDrawingMember, LayoutPictureCrop } from "@docen/layout";
import type { SourceRectangleOptions } from "@office-open/core/drawing";
import type { PictureOptions } from "@office-open/pptx";

import { effectPayloadOf } from "./effect-payload";
import { emuOf, type Xform } from "./geometry";
import { outlineLineOf } from "./shape-fill";
import type { TextFieldContext } from "./text";

const PIC_MIME: Record<string, string> = {
  png: "image/png",
  jpg: "image/jpeg",
  gif: "image/gif",
  bmp: "image/bmp",
  ico: "image/x-icon",
  svg: "image/svg+xml",
};

/** The byte dimensions of the raster formats Office accepts as picture
 *  bullets; SVG reads its root extent, while unsupported formats fall back
 *  to the square bullet Office draws when it cannot infer an extent. */
export interface PictureBulletDimensions {
  width: number;
  height: number;
}

export function pictureBulletDimensionsOf(
  bytes: Uint8Array,
  path: string,
): PictureBulletDimensions {
  const dimensions =
    pngDimensionsOf(bytes) ??
    jpegDimensionsOf(bytes) ??
    gifDimensionsOf(bytes) ??
    bmpDimensionsOf(bytes) ??
    icoDimensionsOf(bytes) ??
    svgDimensionsOf(bytes, path);
  return dimensions && dimensions.width > 0 && dimensions.height > 0
    ? dimensions
    : { width: 1, height: 1 };
}

function pngDimensionsOf(bytes: Uint8Array): PictureBulletDimensions | undefined {
  if (bytes.length < 24) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(0) !== 0x89504e47 || view.getUint32(4) !== 0x0d0a1a0a) return undefined;
  return { width: view.getUint32(16), height: view.getUint32(20) };
}

function jpegDimensionsOf(bytes: Uint8Array): PictureBulletDimensions | undefined {
  if (bytes.length < 4 || bytes[0] !== 0xff || bytes[1] !== 0xd8) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let offset = 2;
  while (offset + 4 <= bytes.length) {
    if (bytes[offset] !== 0xff) {
      offset += 1;
      continue;
    }
    const marker = bytes[offset + 1]!;
    const isStandalone = marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7);
    if (isStandalone) {
      offset += 2;
      continue;
    }
    const length = view.getUint16(offset + 2);
    const isStartOfFrame =
      marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc;
    if (isStartOfFrame && offset + 9 <= bytes.length) {
      return { height: view.getUint16(offset + 5), width: view.getUint16(offset + 7) };
    }
    if (length < 2) return undefined;
    offset += 2 + length;
  }
  return undefined;
}

function gifDimensionsOf(bytes: Uint8Array): PictureBulletDimensions | undefined {
  if (bytes.length < 10) return undefined;
  const header = new TextDecoder("ascii").decode(bytes.subarray(0, 6));
  if (header !== "GIF87a" && header !== "GIF89a") return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  return { width: view.getUint16(6, true), height: view.getUint16(8, true) };
}

function bmpDimensionsOf(bytes: Uint8Array): PictureBulletDimensions | undefined {
  if (bytes.length < 26 || bytes[0] !== 0x42 || bytes[1] !== 0x4d) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  return { width: Math.abs(view.getInt32(18, true)), height: Math.abs(view.getInt32(22, true)) };
}

function icoDimensionsOf(bytes: Uint8Array): PictureBulletDimensions | undefined {
  if (bytes.length < 8 || bytes[0] !== 0 || bytes[1] !== 0 || bytes[2] !== 1 || bytes[3] !== 0) {
    return undefined;
  }
  return { width: bytes[6] === 0 ? 256 : bytes[6]!, height: bytes[7] === 0 ? 256 : bytes[7]! };
}

function svgDimensionsOf(bytes: Uint8Array, path: string): PictureBulletDimensions | undefined {
  if (!path.toLowerCase().endsWith(".svg")) return undefined;
  const markup = new TextDecoder().decode(bytes);
  const root = /<svg\b[^>]*>/i.exec(markup)?.[0] ?? "";
  const width = svgNumberAttribute(root, "width");
  const height = svgNumberAttribute(root, "height");
  if (width != null && height != null) return { width, height };
  const viewBox =
    /viewBox\s*=\s*["']\s*([-+0-9.eE]+)[\s,]+([-+0-9.eE]+)[\s,]+([-+0-9.eE]+)[\s,]+([-+0-9.eE]+)/.exec(
      root,
    );
  if (!viewBox) return undefined;
  return { width: Number(viewBox[3]), height: Number(viewBox[4]) };
}

function svgNumberAttribute(markup: string, name: string): number | undefined {
  const match = new RegExp(`${name}\\s*=\\s*["']\\s*([-+0-9.eE]+)`).exec(markup);
  const value = match == null ? undefined : Number(match[1]);
  return value == null || !Number.isFinite(value) || value <= 0 ? undefined : value;
}

/** Bytes → base64 (btoa works in browsers and Node >= 16). */
function base64Of(bytes: Uint8Array): string {
  let bin = "";
  for (let i = 0; i < bytes.length; i += 0x8000) {
    bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  }
  return btoa(bin);
}

/** The base contract's three data shapes → the data URL the painter loads;
 *  emf/wmf have no browser decoder, so they resolve to undefined. */
export function pictureSrcOf(data: unknown, type: string | undefined): string | undefined {
  const normalizedType = type?.toLowerCase();
  const mime = PIC_MIME[normalizedType ?? ""];
  return typeof data === "string"
    ? data.startsWith("data:")
      ? data
      : normalizedType === "svg" && data.trimStart().startsWith("<")
        ? `data:${mime};base64,${base64Of(new TextEncoder().encode(data))}`
        : mime
          ? `data:${mime};base64,${data}`
          : undefined
    : mime && data instanceof Uint8Array
      ? `data:${mime};base64,${base64Of(data)}`
      : undefined;
}

/** a:srcRect integer-percent insets → the crop fractions the member carries;
 *  an all-zero rect is no crop. */
function cropOf(sr: SourceRectangleOptions | undefined): LayoutPictureCrop | undefined {
  const l = sr?.left ?? 0;
  const t = sr?.top ?? 0;
  const r = sr?.right ?? 0;
  const b = sr?.bottom ?? 0;
  if (!l && !t && !r && !b) return undefined;
  return { left: l / 100, top: t / 100, right: r / 100, bottom: b / 100 };
}

export function pictureMember(
  pic: PictureOptions,
  t: Xform,
  childPath: readonly number[] | undefined,
  context: TextFieldContext = {},
): LayoutDrawingMember | undefined {
  const crop = cropOf(pic.sourceRectangle);
  const width = t.sx * emuOf(pic.width);
  const height = t.sy * emuOf(pic.height);
  const line = outlineLineOf(pic.outline, width, height, context);
  const shadow = outerShadowOf(effectPayloadOf(pic));
  const src = pictureSrcOf(pic.data, pic.type);
  return {
    kind: "picture",
    x: t.sx * emuOf(pic.x) + t.dx,
    y: t.sy * emuOf(pic.y) + t.dy,
    width,
    height,
    ...(src ? { src } : {}),
    ...(pic.flipHorizontal ? { flipH: true } : {}),
    ...(pic.flipVertical ? { flipV: true } : {}),
    ...(pic.rotation ? { rotation: pic.rotation } : {}),
    ...(crop ? { crop } : {}),
    ...(line ? { line } : {}),
    ...(shadow ? { shadow } : {}),
    ...(childPath ? { childPath } : {}),
  };
}
