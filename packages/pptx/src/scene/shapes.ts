// Shape (p:sp) projection: box presets paint the plain shape member, straight
// presets the box diagonal, every other preset expands through the ECMA-376
// evaluator — and a text-carrying shape projects its body instead.

import {
  lineEndMembersOf,
  linePathData,
  measureEmu,
  outerShadowOf,
  presetShapePaths,
  presetShapeTextRect,
} from "@docen/core/geometry";
import {
  emuToPx,
  type LayoutDrawingFill,
  type LayoutDrawingLine,
  type LayoutDrawingMember,
  type LayoutDrawingShadow,
} from "@docen/layout";
import type { GeometryGuide } from "@office-open/core";
import type { CustomGeometryOptions, TextBodyOptions } from "@office-open/core/drawing";
import type { ShapeOptions } from "@office-open/pptx";

import { customGeometryOutlines } from "./custom-geometry";
import { effectPayloadOf } from "./effect-payload";
import { BOX_PRESETS, STRAIGHT_PRESETS, emuOf, geometryOf, type Xform } from "./geometry";
import { outlineLineOf, shapeFillOf, styleOutlineOf } from "./shape-fill";
import { textBlocks, type TextFieldContext } from "./text";

// DrawingML bodyPr default insets (lIns/rIns 0.1", tIns/bIns 0.05").
const BODY_INSET_EMU = { left: 91440, top: 45720, right: 91440, bottom: 45720 };

interface ShapePaint {
  x: number;
  y: number;
  w: number;
  h: number;
  preset?: string;
  adjustments?: readonly GeometryGuide[];
  custom?: CustomGeometryOptions;
  fill?: LayoutDrawingFill;
  opacity?: number;
  line?: LayoutDrawingLine;
  shadow?: LayoutDrawingShadow;
  rotation?: number;
  flipH?: boolean;
  flipV?: boolean;
  childPath?: readonly number[];
}

export function shapeMembers(
  shape: ShapeOptions,
  t: Xform,
  childPath: readonly number[] | undefined,
  context: TextFieldContext = {},
): LayoutDrawingMember[] {
  const outline = styleOutlineOf(shape.properties?.outline, shape.style?.lineReference, context);
  const paint: ShapePaint = {
    x: t.sx * emuOf(shape.x) + t.dx,
    y: t.sy * emuOf(shape.y) + t.dy,
    w: t.sx * emuOf(shape.width),
    h: t.sy * emuOf(shape.height),
    ...geometryOf(shape.properties?.geometry ?? undefined),
    ...(shape.properties?.customGeometry ? { custom: shape.properties.customGeometry } : {}),
    ...shapeFillOf(
      shape.properties?.fill,
      t.sx * emuOf(shape.width),
      t.sy * emuOf(shape.height),
      context,
    ),
    line: outlineLineOf(outline, t.sx * emuOf(shape.width), t.sy * emuOf(shape.height), context),
    shadow: outerShadowOf(effectPayloadOf(shape.properties)),
    ...(shape.rotation ? { rotation: shape.rotation } : {}),
    ...(shape.flipHorizontal ? { flipH: true } : {}),
    ...(shape.flipVertical ? { flipV: true } : {}),
    ...(childPath ? { childPath } : {}),
  };
  // A text-carrying shape projects its body (PowerPoint writes an empty a:p
  // into every bare shape — only non-empty content makes a text box).
  if (hasText(shape.textBody)) {
    return [textBoxMember(shape.textBody, paint, context)];
  }
  const {
    x,
    y,
    w,
    h,
    preset,
    adjustments,
    custom,
    fill,
    opacity,
    line,
    shadow,
    rotation,
    flipH,
    flipV,
    childPath: cp,
  } = paint;

  // Box presets (or none) paint as the plain shape member the renderer knows.
  if (custom) {
    const customOutlines = customGeometryOutlines(custom, w, h);
    if (customOutlines.length > 0) {
      return customOutlines.map((outline) => ({
        kind: "path" as const,
        x,
        y,
        width: w,
        height: h,
        d: outline.d,
        ...(outline.fill && fill ? { fill } : {}),
        ...(outline.fill && opacity != null ? { opacity } : {}),
        ...(outline.stroke && line ? { line } : {}),
        ...(shadow ? { shadow } : {}),
        ...(rotation ? { rotation } : {}),
        ...(flipH || flipV ? { flipH, flipV } : {}),
        ...(cp ? { childPath: cp } : {}),
      }));
    }
  }
  if (!preset || BOX_PRESETS.has(preset)) {
    return [
      {
        kind: "shape",
        x,
        y,
        width: w,
        height: h,
        ...(preset && preset !== "rect" ? { preset } : {}),
        ...(fill ? { fill } : {}),
        ...(opacity != null ? { opacity } : {}),
        ...(line ? { line } : {}),
        ...(shadow ? { shadow } : {}),
        ...(rotation ? { rotation } : {}),
        ...(flipH || flipV ? { flipH, flipV } : {}),
        ...(cp ? { childPath: cp } : {}),
      },
    ];
  }
  // Custom geometry owns the silhouette before any preset fallback. Literal
  // path coordinates expand directly; paths can fill, stroke, or both.
  // A straight line paints the box diagonal; the stroke's end arrows expand
  // into their own fill members beside it.
  if (STRAIGHT_PRESETS.has(preset)) {
    return [
      {
        kind: "path",
        x,
        y,
        width: w,
        height: h,
        d: linePathData(w, h),
        ...(line ? { line } : {}),
        ...(shadow ? { shadow } : {}),
        ...(rotation ? { rotation } : {}),
        ...(flipH || flipV ? { flipH, flipV } : {}),
        ...(cp ? { childPath: cp } : {}),
      },
      ...lineEndMembersOf(line, 0, 0, w, h).map((m) => ({
        ...m,
        x: m.x + x,
        y: m.y + y,
        ...(rotation ? { rotation } : {}),
        ...(cp ? { childPath: cp } : {}),
      })),
    ];
  }
  // Every other preset expands through the ECMA-376 evaluator — one path
  // member per spec path (fill-only/stroke-only layers paint separately).
  // An unknown token falls back to the plain rectangle.
  const outlines = presetShapePaths(preset, w, h, adjustments);
  if (!outlines) {
    return [
      {
        kind: "shape",
        x,
        y,
        width: w,
        height: h,
        ...(fill ? { fill } : {}),
        ...(opacity != null ? { opacity } : {}),
        ...(line ? { line } : {}),
        ...(shadow ? { shadow } : {}),
        ...(rotation ? { rotation } : {}),
        ...(flipH || flipV ? { flipH, flipV } : {}),
        ...(cp ? { childPath: cp } : {}),
      },
    ];
  }
  return outlines.map((o) => ({
    kind: "path",
    x,
    y,
    width: w,
    height: h,
    d: o.d,
    ...(o.fill && fill ? { fill } : {}),
    ...(o.fill && opacity != null ? { opacity } : {}),
    ...(o.stroke && line ? { line } : {}),
    ...(shadow ? { shadow } : {}),
    ...(rotation ? { rotation } : {}),
    ...(flipH || flipV ? { flipH, flipV } : {}),
    ...(cp ? { childPath: cp } : {}),
  }));
}

/** A shape's body counts as text only with non-empty paragraph content —
 *  PowerPoint writes an empty a:p into every bare shape. */
function hasText(body: TextBodyOptions | undefined): body is TextBodyOptions {
  if (!body) return false;
  if (body.text) return true;
  return (body.paragraphs ?? []).some((p) =>
    typeof p === "string" ? p.length > 0 : p.text != null || (p.children?.length ?? 0) > 0,
  );
}

function textBoxMember(
  body: TextBodyOptions,
  paint: ShapePaint,
  context: TextFieldContext,
): LayoutDrawingMember {
  const { w, h, preset, adjustments, custom } = paint;
  const straight = preset != null && STRAIGHT_PRESETS.has(preset);
  // A non-box preset paints its evaluated silhouette under the text (a text
  // ellipse stays an ellipse); the fill layers merge into one d. A straight
  // line skips the evaluator — its d is the box diagonal.
  const outlines = straight
    ? [{ d: linePathData(w, h), fill: false, stroke: true }]
    : custom
      ? customGeometryOutlines(custom, w, h)
      : preset && !BOX_PRESETS.has(preset)
        ? presetShapePaths(preset, w, h, adjustments)
        : undefined;
  const silhouette =
    outlines
      ?.filter((o) => o.fill)
      .map((o) => o.d)
      .join(" ") || undefined;
  const bp = body.bodyProperties;
  // The top-level sugar fields merge into bodyProperties on stringify (an
  // explicit bodyProperties field wins) — the projection reads the same
  // merge so authoring-shaped bodies anchor like their parsed form.
  const anchor = bp?.anchor ?? body.anchor;
  const ins = (v: unknown, def: number) => emuToPx(measureEmu(v) ?? def);
  // Text stacks inside the preset's text rectangle (a circle keeps its words
  // off the rim); the bodyPr insets apply on top of that shrink.
  const tr = preset && !straight ? presetShapeTextRect(preset, w, h, adjustments) : undefined;
  return {
    kind: "textBox",
    x: paint.x,
    y: paint.y,
    width: w,
    height: h,
    ...(preset ? { preset } : {}),
    ...(silhouette ? { d: silhouette } : {}),
    ...(paint.fill ? { fill: paint.fill } : {}),
    ...(paint.opacity != null ? { opacity: paint.opacity } : {}),
    ...(paint.line ? { line: paint.line } : {}),
    ...(paint.shadow ? { shadow: paint.shadow } : {}),
    ...(paint.childPath ? { childPath: paint.childPath } : {}),
    ...(paint.rotation ? { rotation: paint.rotation, rotationAbout: "center" as const } : {}),
    ...(paint.flipH || paint.flipV ? { flipH: paint.flipH, flipV: paint.flipV } : {}),
    insets: {
      left: ins(bp?.lIns, BODY_INSET_EMU.left) + (tr ? Math.max(0, tr.l) : 0),
      top: ins(bp?.tIns, BODY_INSET_EMU.top) + (tr ? Math.max(0, tr.t) : 0),
      right: ins(bp?.rIns, BODY_INSET_EMU.right) + (tr ? Math.max(0, w - tr.r) : 0),
      bottom: ins(bp?.bIns, BODY_INSET_EMU.bottom) + (tr ? Math.max(0, h - tr.b) : 0),
    },
    anchor: anchor === "center" || anchor === "bottom" ? anchor : "top",
    ...(bp?.vertical === "vertical" || bp?.vertical === "vertical270"
      ? { textVertical: bp.vertical }
      : {}),
    ...(bp?.spAutoFit === true || body.autoFit === "shape" ? { autoFit: true } : {}),
    blocks: textBlocks(body, context),
  };
}
