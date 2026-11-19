// Floating drawings: wpg groups (nested groups flattened through their
// child coordinate space), standalone wps shape runs, and floating pictures
// — each anchored to its paragraph through the shared wp:anchor mapping.

import {
  arcToSegments,
  fillOpacityOf,
  lineEndMembersOf,
  linePathData,
  outlineOf,
  outerShadowOf,
  presetShapePaths,
  presetShapeTextRect,
  solidFillOf,
} from "@docen/core/geometry";
import { resolveChartColors } from "@docen/core/paint";

// The picture-border projection (runs.ts) reads the same stroke extractor.
export { outlineOf };
import {
  emuToPx,
  ptToPx,
  type LayoutDrawing,
  type LayoutDrawingAnchor,
  type LayoutDrawingMember,
  type LayoutDrawingLine,
  type LayoutDrawingShadow,
  type LayoutParagraph,
  type LayoutSmartArtNode,
} from "@docen/layout";
import type { GeometryGuide } from "@office-open/core";
import type { CustomGeometryOptions } from "@office-open/core/drawing";
import type { GroupChildMediaData, MediaTransformation } from "@office-open/docx";

import type { ProjectContext } from "./context";
import { isRecord, measureEmu, num, str, type BodyParagraph, type Rec } from "./guards";
import { metafileMembers, pictureSrc } from "./media";
import { projectParagraph } from "./paragraph";
import { parseVmlFallback, vmlTextBlocks, vmlTextboxPicture } from "./vml";

// ── floating drawings (wpg group runs) ──

/** DrawingML text-inset defaults (a:bodyPr), EMU. */
const BODY_INSET_EMU = { left: 91440, right: 91440, top: 45720, bottom: 45720 };

type GroupDrawingData = {
  children: readonly unknown[];
  transformation: MediaTransformation;
  background?: unknown;
  whole?: unknown;
  floating?: unknown;
  vmlFallback?: unknown;
  vmlFallbackMedia?: unknown;
  childOffsetX?: number;
  childOffsetY?: number;
  childExtentWidth?: number;
  childExtentHeight?: number;
};

function smartArtNodesOf(nodes: readonly unknown[]): LayoutSmartArtNode[] {
  return nodes.flatMap((value) => {
    if (!isRecord(value) || typeof value.text !== "string") return [];
    const children = Array.isArray(value.children) ? smartArtNodesOf(value.children) : undefined;
    return [{ text: value.text, ...(children?.length ? { children } : {}) }];
  });
}

function smartArtLayoutOf(layout: unknown): string | undefined {
  if (typeof layout === "string") return layout;
  if (isRecord(layout) && typeof layout.uniqueId === "string") {
    return layout.uniqueId.split("/").pop() || undefined;
  }
  return undefined;
}

export function smartArtMemberOf(
  value: unknown,
  width: number,
  height: number,
  childPath?: readonly number[],
): LayoutDrawingMember | undefined {
  if (!isRecord(value) || !Array.isArray(value.nodes)) return undefined;
  const layout = smartArtLayoutOf(value.layout);
  return {
    kind: "smartArt",
    x: 0,
    y: 0,
    width,
    height,
    ...(layout ? { layout } : {}),
    ...(childPath ? { childPath } : {}),
    nodes: smartArtNodesOf(value.nodes),
  };
}

function isGroupChildMediaData(value: unknown): value is GroupChildMediaData {
  return isRecord(value) && typeof value.type === "string";
}

function isGroupDrawingData(value: unknown): value is GroupDrawingData {
  if (!isRecord(value) || !Array.isArray(value.children)) return false;
  const transformation = value.transformation;
  return (
    isRecord(transformation) &&
    (typeof transformation.width === "number" || typeof transformation.width === "string") &&
    (typeof transformation.height === "number" || typeof transformation.height === "string")
  );
}

function canvasBackgroundMemberOf(
  value: GroupDrawingData,
  width: number,
  height: number,
): LayoutDrawingMember | undefined {
  if (!isRecord(value.background)) return undefined;
  const fill = solidFillOf(value.background.fill);
  const opacity = fillOpacityOf(value.background.fill);
  const shadow = outerShadowOf(value.background.effects ?? value.background.effectDag);
  if (!fill && opacity == null && !shadow) return undefined;
  return {
    kind: "shape",
    x: 0,
    y: 0,
    width,
    height,
    preset: "rect",
    ...(fill ? { fill } : {}),
    ...(opacity == null ? {} : { opacity }),
    ...(shadow ? { shadow } : {}),
  };
}

function canvasWholeMemberOf(
  value: GroupDrawingData,
  width: number,
  height: number,
): LayoutDrawingMember | undefined {
  if (!isRecord(value.whole)) return undefined;
  const line = outlineOf(value.whole.outline);
  const shadow = outerShadowOf(value.whole.effects ?? value.whole.effectDag);
  if (!line && !shadow) return undefined;
  return {
    kind: "shape",
    x: 0,
    y: 0,
    width,
    height,
    preset: "rect",
    ...(line ? { line } : {}),
    ...(shadow ? { shadow } : {}),
  };
}

function vmlFallbackMediaOf(value: GroupDrawingData): Rec[] {
  return Array.isArray(value.vmlFallbackMedia)
    ? value.vmlFallbackMedia.filter((item): item is Rec => isRecord(item))
    : [];
}

function vmlFallbackMediaItemOf(media: readonly Rec[], relationship: unknown): Rec | undefined {
  const name = str(relationship)?.replace(/^\{|\}$/g, "");
  if (!name) return undefined;
  return media.find((item) => str(item.fileName)?.replace(/^\{|\}$/g, "") === name);
}

function vmlFallbackMembersOf(value: GroupDrawingData): LayoutDrawingMember[] {
  const shapes = parseVmlFallback(value.vmlFallback);
  if (shapes.length === 0) return [];
  const media = vmlFallbackMediaOf(value);
  const members: LayoutDrawingMember[] = [];
  for (const item of shapes) {
    const shape = item.shape;
    const style = isRecord(shape.style) ? shape.style : {};
    const width = cssLength(style.width);
    const height = cssLength(style.height);
    if (width == null || height == null || width <= 0 || height <= 0) continue;
    const x = cssLength(style.left) ?? 0;
    const y = cssLength(style.top) ?? 0;
    const common = { x, y, width, height };
    const imageData = isRecord(shape.imagedata) ? shape.imagedata : undefined;
    const image = vmlFallbackMediaItemOf(media, imageData?.relationshipId);
    const imageSource = image ? pictureSrc(image) : undefined;
    const textBlocks = vmlTextParagraphs(shape);
    if (textBlocks.length > 0) {
      members.push({
        kind: "textBox",
        ...common,
        insets: {
          left: ptToPx(7.2),
          top: ptToPx(3.6),
          right: ptToPx(7.2),
          bottom: ptToPx(3.6),
        },
        blocks: [
          ...(image
            ? [
                {
                  kind: "paragraph" as const,
                  inline: [
                    {
                      kind: "picture" as const,
                      widthPx: width,
                      heightPx: height,
                      ...(imageSource ? { src: imageSource } : {}),
                    },
                  ],
                  align: "center" as const,
                },
              ]
            : []),
          ...textBlocks,
        ],
      });
      continue;
    }
    if (item.type === "image") {
      members.push({
        kind: "picture",
        ...common,
        ...(imageSource ? { src: imageSource } : {}),
      });
      continue;
    }
    const line =
      shape.stroked === false
        ? undefined
        : ({
            px: cssLength(shape.strokeweight) ?? ptToPx(1),
            color: str(shape.strokecolor)?.replace(/^#/, ""),
          } satisfies LayoutDrawingLine);
    const fill = shape.filled === false ? undefined : str(shape.fillcolor)?.replace(/^#/, "");
    const preset =
      item.type === "oval"
        ? "ellipse"
        : item.type === "roundrect"
          ? "roundRect"
          : item.type === "rect" || item.type === "shape"
            ? "rect"
            : undefined;
    if (item.type === "line") {
      members.push({ kind: "path", ...common, d: linePathData(width, height), line });
    } else {
      members.push({
        kind: "shape",
        ...common,
        ...(preset ? { preset } : {}),
        ...(fill ? { fill } : {}),
        ...(line ? { line } : {}),
      });
    }
  }
  return members;
}

/** A picture's adjustment effects → the renderer description: the percent
 *  blip effects (luminance/hsl/grayscale/blur) map into a CSS-filter
 *  composite string; the shape's outer shadow resolves distance+direction
 *  into a px offset. The alpha modulate comes back separately (the leaf
 *  fades natively, no pixels); the color-mapping effects the filter grammar
 *  cannot express (duotone, bi-level, tint, color replace) stay unprojected. */
export function pictureAdjustOf(
  pic: Rec,
): { filter?: string; opacity?: number; shadow?: LayoutDrawingShadow } | undefined {
  const effects = pic.blipEffects;
  if (!isRecord(effects) && !isRecord(pic.effects)) return undefined;
  const css: string[] = [];
  let opacity: number | undefined;
  if (isRecord(effects)) {
    const lum = isRecord(effects.luminance) ? effects.luminance : undefined;
    if (lum) {
      const bright = num(lum.bright);
      const contrast = num(lum.contrast);
      if (bright) css.push(`brightness(${(1 + bright / 100).toFixed(2)})`);
      if (contrast) css.push(`contrast(${(1 + contrast / 100).toFixed(2)})`);
    }
    const hsl = isRecord(effects.hsl) ? effects.hsl : undefined;
    if (hsl) {
      const hue = num(hsl.hue);
      const saturation = num(hsl.saturation);
      if (hue) css.push(`hue-rotate(${hue}deg)`);
      if (saturation) css.push(`saturate(${(1 + saturation / 100).toFixed(2)})`);
    }
    if (effects.grayscale === true) css.push("grayscale(1)");
    const blur = isRecord(effects.blur) ? num(effects.blur.radius) : undefined;
    if (blur) css.push(`blur(${emuToPx(blur).toFixed(1)}px)`);
    const alpha = isRecord(effects.alphaModulateFixed)
      ? num(effects.alphaModulateFixed.amount)
      : undefined;
    if (alpha != null && alpha < 100) opacity = Math.max(0, alpha / 100);
  }
  const shadow = outerShadowOf(pic.effects);
  if (!css.length && opacity == null && shadow == null) return undefined;
  return {
    ...(css.length ? { filter: css.join(" ") } : {}),
    ...(opacity != null ? { opacity } : {}),
    ...(shadow ? { shadow } : {}),
  };
}

/** Word's eight ST_RelativeHorizontalPosition values → the four semantic
 *  axes the painter resolves (margin/insideMargin/character → column,
 *  outsideMargin → rightMargin — the unmirrored reading). */
const H_RELATIVE: Record<string, LayoutDrawingAnchor["horizontal"]["relative"]> = {
  column: "column",
  margin: "column",
  insideMargin: "column",
  character: "column",
  leftMargin: "leftMargin",
  rightMargin: "rightMargin",
  outsideMargin: "rightMargin",
  page: "page",
};

/** ST_RelativeVerticalPosition → four axes (margin/insideMargin → topMargin,
 *  line → paragraph, outsideMargin → bottomMargin). */
const V_RELATIVE: Record<string, LayoutDrawingAnchor["vertical"]["relative"]> = {
  paragraph: "paragraph",
  line: "paragraph",
  margin: "topMargin",
  insideMargin: "topMargin",
  topMargin: "topMargin",
  bottomMargin: "bottomMargin",
  outsideMargin: "bottomMargin",
  page: "page",
};

/** One position axis (align > posOffset > percentOffset) → the anchor spec;
 *  an empty position collapses to offset 0 on the fallback axis. */
function anchorAxis<R extends string, A extends string>(
  pos: unknown,
  relativeTable: Record<string, R>,
  fallback: R,
  alignTable: Record<string, A>,
): { relative: R; offsetPx?: number; percent?: number; align?: A } {
  const axis = isRecord(pos) ? pos : {};
  const relative = relativeTable[str(axis.relative) ?? ""] ?? fallback;
  const align = alignTable[str(axis.align) ?? ""];
  if (align) return { relative, align };
  const offsetEmu = measureEmu(axis.offset);
  if (offsetEmu != null) return { relative, offsetPx: emuToPx(offsetEmu) };
  const pct = num(axis.percentOffset);
  if (pct != null) return { relative, percent: pct / 1000 };
  return { relative, offsetPx: 0 };
}

/** a:custGeom path coordinates arrive as strings (guide-resolved literals). */
function coord(v: unknown): number {
  const n = typeof v === "string" ? Number(v) : num(v);
  return n != null && Number.isFinite(n) ? n : 0;
}

/** Resolve `wp14:sizeRelH/V` against the drawing's section. Word uses a
 *  positive percentage as the rendered extent; zero and unsupported bases
 *  keep the declared `wp:extent`. */
function relativeExtentPx(
  floating: unknown,
  axis: "horizontal" | "vertical",
  declaredPx: number,
  ctx: ProjectContext,
): number {
  const f = isRecord(floating) ? floating : {};
  const relativeValue = axis === "horizontal" ? f.horizontalSize : f.verticalSize;
  const relative = isRecord(relativeValue) ? relativeValue : undefined;
  const percent = num(relative?.percent);
  const geometry = ctx.pageGeometry;
  // A zero percentage is Word's "auto-size from the extent", not a zero box.
  if (percent == null || percent <= 0 || !geometry) return declaredPx;
  if (axis === "horizontal") {
    if (relative?.relative === "page") return (geometry.pageWidthPx * percent) / 100;
    if (relative?.relative === "margin") return (geometry.contentWidthPx * percent) / 100;
    if (relative?.relative === "leftMargin") return geometry.contentLeftPx;
    if (relative?.relative === "rightMargin")
      return geometry.pageWidthPx - geometry.contentLeftPx - geometry.contentWidthPx;
  } else {
    if (relative?.relative === "page") return (geometry.pageHeightPx * percent) / 100;
    if (relative?.relative === "margin") return (geometry.contentHeightPx * percent) / 100;
    if (relative?.relative === "topMargin") return geometry.contentTopPx;
    if (relative?.relative === "bottomMargin")
      return geometry.pageHeightPx - geometry.contentTopPx - geometry.contentHeightPx;
  }
  return declaredPx;
}

/** a:custGeom pathLst → SVG path data scaled from the path's own space
 *  (path @w/@h) into the member box. moveTo/lineTo/quadBezTo/cubicBezTo/close
 *  convert directly; arcTo (elliptical-by-angle) emits cubic segments through
 *  the shared arc converter — the current point (tracked in box coordinates;
 *  close returns it to the subpath's start) is on the ellipse at the start
 *  angle, which is what the converter derives its center from. The command
 *  union is the parse contract, so a token mismatch fails at compile time. */
function customGeometryPath(
  cg: CustomGeometryOptions,
  width: number,
  height: number,
): string | undefined {
  const parts: string[] = [];
  const r2 = (v: number): number => Math.round(v * 100) / 100;
  for (const p of cg.pathList ?? []) {
    const sx = p.w ? width / p.w : 1;
    const sy = p.h ? height / p.h : 1;
    const x = (v: string): number => r2(coord(v) * sx);
    const y = (v: string): number => r2(coord(v) * sy);
    // Current point + subpath start in box coordinates (arcTo needs the
    // current point; close hands it back the subpath's start).
    let cx = 0;
    let cy = 0;
    let startX = 0;
    let startY = 0;
    for (const cmd of p.commands ?? []) {
      switch (cmd.command) {
        case "moveTo":
          cx = x(cmd.point.x);
          cy = y(cmd.point.y);
          startX = cx;
          startY = cy;
          parts.push(`M ${cx} ${cy}`);
          break;
        case "lineTo":
          cx = x(cmd.point.x);
          cy = y(cmd.point.y);
          parts.push(`L ${cx} ${cy}`);
          break;
        case "quadBezTo":
          parts.push(
            `Q ${x(cmd.points[0].x)} ${y(cmd.points[0].y)} ${x(cmd.points[1].x)} ${y(cmd.points[1].y)}`,
          );
          cx = x(cmd.points[1].x);
          cy = y(cmd.points[1].y);
          break;
        case "cubicBezTo":
          parts.push(
            `C ${x(cmd.points[0].x)} ${y(cmd.points[0].y)} ${x(cmd.points[1].x)} ${y(cmd.points[1].y)} ${x(cmd.points[2].x)} ${y(cmd.points[2].y)}`,
          );
          cx = x(cmd.points[2].x);
          cy = y(cmd.points[2].y);
          break;
        case "close":
          parts.push("Z");
          cx = startX;
          cy = startY;
          break;
        case "arcTo": {
          // Angles are 1/60000 degree (DrawingML's ST_Angle); radii scale
          // with their axis — an axis-aligned ellipse stays axis-aligned.
          const rx = coord(cmd.widthRadius) * sx;
          const ry = coord(cmd.heightRadius) * sy;
          const st = ((coord(cmd.startAngle) / 60000) * Math.PI) / 180;
          const sw = ((coord(cmd.sweepAngle) / 60000) * Math.PI) / 180;
          const segments = arcToSegments(cx, cy, rx, ry, st, sw);
          for (const seg of segments) {
            parts.push(
              `C ${r2(seg.c1x)} ${r2(seg.c1y)} ${r2(seg.c2x)} ${r2(seg.c2y)} ${r2(seg.x)} ${r2(seg.y)}`,
            );
          }
          const end = segments[segments.length - 1];
          if (end) {
            cx = end.x;
            cy = end.y;
          }
          break;
        }
      }
    }
  }
  return parts.length > 0 ? parts.join(" ") : undefined;
}

/** px-per-EMU for a group's child space: the box's px extent over chExt — or
 *  over the group's own EMU extent when chExt is absent (children share its
 *  units); no extent at all degrades to the plain EMU→px factor. */
function childScale(boxPx: number, chExt: number | undefined, extEmu: number | undefined): number {
  if (chExt) return boxPx / chExt;
  if (extEmu) return boxPx / extEmu;
  return emuToPx(1);
}

/** A flip on a group mirrors every descendant's box within that group's own
 *  box. Nested flips stack, so the recursion carries the list and applies
 *  each mirror outermost-first to the member's final box. */
interface GroupMirror {
  h: boolean;
  v: boolean;
  x: number;
  y: number;
  width: number;
  height: number;
}

/** Shape body children can be wrapped by block-level SDT/custom-XML containers.
 * Word shows their content bare, so project those descendants transparently. */
function shapeBlocksOf(children: readonly unknown[], ctx: ProjectContext): LayoutParagraph[] {
  const blocks: LayoutParagraph[] = [];
  let inlineRuns: unknown[] = [];
  const pushInlineParagraph = (): void => {
    if (inlineRuns.length === 0) return;
    const block = projectParagraph({ children: inlineRuns } as BodyParagraph, ctx);
    if (block) blocks.push(block);
    inlineRuns = [];
  };

  for (const child of children) {
    if (typeof child === "string" || (isRecord(child) && "text" in child)) {
      inlineRuns.push(child);
      continue;
    }
    pushInlineParagraph();
    if (!isRecord(child)) continue;
    if ("paragraph" in child) {
      const block = projectParagraph(child.paragraph as BodyParagraph, ctx);
      if (block) blocks.push(block);
      continue;
    }
    const sdt = isRecord(child.sdt) ? child.sdt : undefined;
    if (Array.isArray(sdt?.children)) {
      blocks.push(...shapeBlocksOf(sdt.children, ctx));
      continue;
    }
    const customXml = isRecord(child.customXml) ? child.customXml : undefined;
    if (Array.isArray(customXml?.children)) {
      blocks.push(...shapeBlocksOf(customXml.children, ctx));
      continue;
    }
    if (!Array.isArray(child.children)) continue;
    const block = projectParagraph(child as BodyParagraph, ctx);
    if (block) blocks.push(block);
  }
  pushInlineParagraph();
  return blocks;
}

/** One wps shape (group child data or a standalone WpsShapeOptions run) → the
 *  drawing members at `x,y` sized `width×height` (a multi-path preset yields
 *  one member per spec path — a shape's fill-only and stroke-only layers paint
 *  separately). A shape with txbx content is a text box: its paragraphs
 *  project as blocks (full style cascade) for the renderer to stack in the
 *  box. An empty children array is a shape without text, not an empty box. */
function wpsMemberOf(
  data: unknown,
  x: number,
  y: number,
  width: number,
  height: number,
  ctx: ProjectContext,
): LayoutDrawingMember[] {
  if (!isRecord(data)) return [];
  const fill = solidFillOf(data.fill);
  const line = outlineOf(data.outline);
  const shadow = outerShadowOf(data.effects);
  // 0.13.0 renamed ShapeCoreOptions.presetGeometry → geometry and widened it to
  // the ShapeType token shorthand | PresetGeometryOptions (whose
  // adjustmentValues override the preset's default guide values).
  const preset =
    typeof data.geometry === "string"
      ? data.geometry
      : isRecord(data.geometry)
        ? str(data.geometry.preset)
        : undefined;
  const adjustments =
    isRecord(data.geometry) && Array.isArray(data.geometry.adjustmentValues)
      ? (data.geometry.adjustmentValues as readonly GeometryGuide[])
      : undefined;
  const children = Array.isArray(data.children) ? data.children : [];
  // The shape's own a:xfrm @rot (degrees) — Word's diagonal watermark.
  // The xfrm flips stay unprojected here: the LayoutDrawing's flipH/flipV
  // (threaded below) hand them to the painter's single mirror group.
  const rotation = isRecord(data.transformation) ? num(data.transformation.rotation) : undefined;
  if (children.length > 0) {
    const bodyPr = isRecord(data.bodyProperties) ? data.bodyProperties : {};
    // Insets are EMU or universal measure; BODY_INSET_EMU is the Word
    // default applied whenever the side is absent.
    const ins = (v: unknown, fallback: number): number => {
      const emu = measureEmu(v);
      return emu != null ? emuToPx(emu) : emuToPx(fallback);
    };
    const blocks = shapeBlocksOf(children, ctx);
    // A non-box preset paints its evaluated silhouette instead of the plain
    // rectangle (Word's prstGeom under the body). The fill layers merge into
    // one d (a donut's subpaths share the fill); with none, the stroke-only
    // preset carries its outline path (line, arc). A straight line skips the
    // evaluator — its d is the box diagonal.
    const straight = preset === "line" || preset === "straightConnector1";
    const outlines = straight
      ? [{ d: linePathData(width, height), fill: false, stroke: true }]
      : preset && preset !== "rect" && preset !== "roundRect" && preset !== "ellipse"
        ? presetShapePaths(preset, width, height, adjustments)
        : undefined;
    const silhouette = outlines
      ? (outlines.some((o) => o.fill) ? outlines.filter((o) => o.fill) : outlines)
          .map((o) => o.d)
          .join(" ")
      : undefined;
    // A straight line's arrows ride beside the text member (they fill the
    // line color, so they cannot merge into the silhouette's paint) at the
    // unflipped diagonal's corners — the painter's mirror group flips them.
    const arrows = straight ? lineEndMembersOf(line, 0, 0, width, height) : [];
    return [
      {
        kind: "textBox",
        x,
        y,
        width,
        height,
        ...(rotation != null && rotation !== 0 ? { rotation } : {}),
        // The shape's own spPr paint — a txbx box draws under its text even
        // when the body is empty (Word's plain text box). The preset travels
        // with it: a text-carrying ellipse paints as an ellipse.
        ...(preset ? { preset } : {}),
        ...(silhouette ? { d: silhouette } : {}),
        ...(fill ? { fill } : {}),
        ...(line
          ? {
              line: {
                px: line.px,
                ...(line.color ? { color: line.color } : {}),
                ...(line.cap ? { cap: line.cap } : {}),
                ...(line.join ? { join: line.join } : {}),
                ...(line.dash ? { dash: line.dash } : {}),
              },
            }
          : {}),
        insets: (() => {
          // Word stacks the text inside the preset's text rectangle (the ECMA
          // "rect" guides — a circle keeps its words off the rim); the bodyPr
          // insets apply on top of that shrink. Presets without a rect
          // definition (the plain box) evaluate to undefined: zero extra.
          const tr = preset ? presetShapeTextRect(preset, width, height, adjustments) : undefined;
          return {
            left: ins(bodyPr.lIns, BODY_INSET_EMU.left) + (tr ? Math.max(0, tr.l) : 0),
            top: ins(bodyPr.tIns, BODY_INSET_EMU.top) + (tr ? Math.max(0, tr.t) : 0),
            right: ins(bodyPr.rIns, BODY_INSET_EMU.right) + (tr ? Math.max(0, width - tr.r) : 0),
            bottom: ins(bodyPr.bIns, BODY_INSET_EMU.bottom) + (tr ? Math.max(0, height - tr.b) : 0),
          };
        })(),
        // VerticalAnchor is already full-word ("top"/"center"/"bottom");
        // justify/distribute stretch to the box — treated as top until then.
        anchor: bodyPr.anchor === "center" || bodyPr.anchor === "bottom" ? bodyPr.anchor : "top",
        // bodyPr @vert — only the two rotated layouts project (the stacked
        // variants need per-glyph upright layout the renderer has no model
        // for); they render as horizontal, a registered gap.
        ...(bodyPr.vertical === "vertical" || bodyPr.vertical === "vertical270"
          ? { textVertical: bodyPr.vertical }
          : {}),
        ...(shadow ? { shadow } : {}),
        // a:spAutoFit: Word draws the box shrunk to its text — the declared
        // extent's height is stale and must not drive vertical centering.
        ...(bodyPr.spAutoFit === true ? { autoFit: true } : {}),
        // bodyPr @compatLnSpc is deliberately not threaded: Word's own layout
        // engine ignores it for wps text boxes (the txbxContent is laid out by
        // the standard paragraph rules — grid snap and half-leading included;
        // pixel-verified against the reference render), so the attribute only
        // matters to PowerPoint-native consumers.
        blocks,
      },
      ...arrows,
    ];
  }
  // Straight connector (a straight line across its box) and custom
  // geometry both project to path members; the box-like presets stay
  // shape members.
  if (preset === "line" || preset === "straightConnector1") {
    return [
      {
        kind: "path",
        x,
        y,
        width,
        height,
        d: linePathData(width, height),
        fill,
        line,
        ...(shadow ? { shadow } : {}),
      },
      // The unflipped diagonal's corners — the painter's mirror group flips
      // the whole member set (segment and arrows alike) in one group.
      ...lineEndMembersOf(line, 0, 0, width, height),
    ];
  }
  if (preset == null) {
    const d = data.customGeometry
      ? customGeometryPath(data.customGeometry as CustomGeometryOptions, width, height)
      : undefined;
    if (d)
      return [{ kind: "path", x, y, width, height, d, fill, line, ...(shadow ? { shadow } : {}) }];
    return [];
  }
  // Every non-box preset expands through the ECMA-376 evaluator into one
  // path member per spec path — the painter has no native geometry for
  // them, and a preset's fill-only/stroke-only layers must paint
  // separately (fill "none" paths carry no fill; stroke=false paths carry
  // no outline). An unknown token falls through to the shape member —
  // today's behavior for tokens the data module doesn't define.
  if (preset !== "rect" && preset !== "roundRect" && preset !== "ellipse") {
    const outlines = presetShapePaths(preset, width, height, adjustments);
    if (outlines) {
      return outlines.map((o) => ({
        kind: "path" as const,
        x,
        y,
        width,
        height,
        d: o.d,
        ...(o.fill && fill ? { fill } : {}),
        ...(o.stroke && line ? { line } : {}),
        ...(shadow ? { shadow } : {}),
      }));
    }
  }
  const opacity = fillOpacityOf(data.fill);
  return [
    {
      kind: "shape",
      x,
      y,
      width,
      height,
      preset,
      fill,
      ...(opacity != null ? { opacity } : {}),
      line,
      ...(shadow ? { shadow } : {}),
    },
  ];
}

/** One group level's child-space → drawing-box-px mapping, threaded through
 *  the recursion: a member at child-space EMU `off` lands at
 *  `origin + (off - chOff) * scale` px; a nested group composes its own
 *  chOff/chExt on top (origin = its own box position, scale = its box extent
 *  over its chExt). Children are the office-open GroupChildMediaData union —
 *  the same contract stringify consumes, so field/token drift fails here at
 *  compile time. */
/** a:srcRect crops the source image per side, as signed fractions — negative
 *  insets (ST_Percentage < 0) pad the source outward. office-open's picture
 *  parse (readSourceRectangle) emits the RAW ST_Percentage int (100000 =
 *  100%), despite SourceRectangleOptions documenting integer percent — flip
 *  to /100 when that contract breach is fixed upstream. */
export function cropOf(
  pic: unknown,
): { left: number; top: number; right: number; bottom: number } | undefined {
  const sr = isRecord(pic) && isRecord(pic.sourceRectangle) ? pic.sourceRectangle : undefined;
  if (!sr) return undefined;
  const pct = (v: unknown): number | undefined =>
    typeof v === "number" && v !== 0 ? v / 100000 : undefined;
  const crop = {
    left: pct(sr.left) ?? 0,
    top: pct(sr.top) ?? 0,
    right: pct(sr.right) ?? 0,
    bottom: pct(sr.bottom) ?? 0,
  };
  return crop.left !== 0 || crop.top !== 0 || crop.right !== 0 || crop.bottom !== 0
    ? crop
    : undefined;
}

function walkGroup(
  group: { children: readonly unknown[] },
  originX: number,
  originY: number,
  scaleX: number,
  scaleY: number,
  chOffX: number,
  chOffY: number,
  out: LayoutDrawingMember[],
  ctx: ProjectContext,
  mirrors?: readonly GroupMirror[],
  path: readonly number[] = [],
): void {
  for (let i = 0; i < group.children.length; i++) {
    const rawChild = group.children[i];
    if (!isGroupChildMediaData(rawChild)) continue;
    const child = rawChild;
    if (!("transformation" in child)) continue;
    const t: MediaTransformation = child.transformation;
    const off = t.offset;
    if (off?.x === undefined || off.y === undefined) continue;
    const offsetX = measureEmu(off.x);
    const offsetY = measureEmu(off.y);
    const widthEmu = measureEmu(t.width);
    const heightEmu = measureEmu(t.height);
    if (
      offsetX === undefined ||
      offsetY === undefined ||
      widthEmu === undefined ||
      heightEmu === undefined
    )
      continue;
    let x = originX + (offsetX - chOffX) * scaleX;
    let y = originY + (offsetY - chOffY) * scaleY;
    const width = widthEmu * scaleX;
    const height = heightEmu * scaleY;
    for (const m of mirrors ?? []) {
      if (m.h) x = 2 * m.x + m.width - x - width;
      if (m.v) y = 2 * m.y + m.height - y - height;
    }
    // The member's index path through the group children (nested groups
    // extend it) — how the PM side re-finds the child node from a member hit.
    const childPath = [...path, i];

    // Nested wpg group: flatten in place — its members land in this drawing's
    // box through the composed mapping (Word renders the group tree unrolled).
    if (child.type === "wpg") {
      const own: GroupMirror | undefined =
        t.flipHorizontal === true || t.flipVertical === true
          ? {
              h: t.flipHorizontal === true,
              v: t.flipVertical === true,
              x,
              y,
              width,
              height,
            }
          : undefined;
      walkGroup(
        child,
        x,
        y,
        childScale(width, child.childExtentWidth, widthEmu),
        childScale(height, child.childExtentHeight, heightEmu),
        child.childOffsetX ?? 0,
        child.childOffsetY ?? 0,
        out,
        ctx,
        own ? [...(mirrors ?? []), own] : mirrors,
        childPath,
      );
      continue;
    }

    if (child.type === "wps") {
      // Published 0.12.3 parse bug stringified nested shape data — a
      // non-object data skips the member (absence over corrupt geometry).
      if (child.data == null || typeof child.data !== "object") continue;
      for (const member of wpsMemberOf(child.data, x, y, width, height, ctx)) {
        out.push({ ...member, childPath });
      }
    } else if (child.type === "chartEx") {
      const data = (child as { chartExOptions?: unknown }).chartExOptions;
      out.push({
        kind: "chartEx",
        x,
        y,
        width,
        height,
        childPath,
        chartEx: data ?? {},
      });
    } else if (child.type === "chart") {
      // The group child carries the bare ChartSpaceOptions (chartOptions) —
      // the transformation lives on the member itself.
      const data = (child as { chartOptions?: unknown }).chartOptions;
      if (data != null && typeof data === "object") {
        out.push({ kind: "chart", x, y, width, height, childPath, chart: data });
      }
    } else {
      // Everything else is treated as a picture member: real media children
      // carry bytes; chart/contentPart children have none and pictureSrc
      // yields undefined — the painter's empty-frame placeholder. A metafile
      // child expands into its vector replay instead, offset by the child
      // box (replay members are box-relative).
      const replay = metafileMembers(child, width, height, cropOf(child));
      if (replay) {
        out.push(...replay.map((m) => ({ ...m, x: m.x + x, y: m.y + y, childPath })));
      } else {
        out.push({
          kind: "picture",
          x,
          y,
          width,
          height,
          childPath,
          src: pictureSrc(child),
          flipH: t.flipHorizontal === true || undefined,
          flipV: t.flipVertical === true || undefined,
          crop: cropOf(child),
        });
      }
    }
  }
}

/** One wpg group run (GroupOptions) → a LayoutDrawing anchored to its
 *  paragraph. Members carry the group's child coordinate space (chOff/chExt)
 *  already resolved into px-in-box, nested groups flattened. A wps child
 *  whose `data` is not a record is skipped — the published 0.12.3 parse
 *  stringified nested shape data, so those members render as absence rather
 *  than corrupt geometry. */
export function projectDrawing(value: unknown, ctx: ProjectContext): LayoutDrawing | undefined {
  if (!isGroupDrawingData(value)) return undefined;
  const group = value;
  const extW = measureEmu(group.transformation.width);
  const extH = measureEmu(group.transformation.height);
  if (extW == null || extH == null || extW <= 0 || extH <= 0) return undefined;
  const width = relativeExtentPx(group.floating, "horizontal", emuToPx(extW), ctx);
  const height = relativeExtentPx(group.floating, "vertical", emuToPx(extH), ctx);
  const rotation = group.transformation.rotation;
  const { anchor, wrap, wrapSide, contour, behind, zIndex, distances } = drawingAnchorOf(
    group.floating,
    width,
    height,
  );

  // Child coordinate space: chOff/chExt → the group's EMU box. A missing
  // chExt means the children already live in the group's own units (1:1).
  // A flip on the top-level group mirrors that whole child space within the
  // drawing's own box — the same mirror stack nested groups extend.
  const topMirror: GroupMirror | undefined =
    group.transformation.flipHorizontal === true || group.transformation.flipVertical === true
      ? {
          h: group.transformation.flipHorizontal === true,
          v: group.transformation.flipVertical === true,
          x: 0,
          y: 0,
          width,
          height,
        }
      : undefined;
  const members: LayoutDrawingMember[] = [];
  const background = canvasBackgroundMemberOf(group, width, height);
  if (background) members.push(background);
  walkGroup(
    group,
    0,
    0,
    childScale(width, group.childExtentWidth, extW),
    childScale(height, group.childExtentHeight, extH),
    group.childOffsetX ?? 0,
    group.childOffsetY ?? 0,
    members,
    ctx,
    topMirror ? [topMirror] : undefined,
  );
  if (members.length === (background ? 1 : 0)) {
    const fallbackMembers = vmlFallbackMembersOf(group);
    if (fallbackMembers.length > 0) members.push(...fallbackMembers);
  }
  const whole = canvasWholeMemberOf(group, width, height);
  if (whole) members.push(whole);
  return {
    anchor,
    width,
    height,
    members,
    wrap,
    wrapSide,
    ...(contour ? { contour } : {}),
    behind,
    ...(zIndex != null ? { zIndex } : {}),
    distances,
    ...(rotation ? { rotation } : {}),
  };
}

/** wp:anchor positioning shared by every floating drawing kind (group, wps
 *  shape, picture) — every relativeFrom axis plus the offset/align choice;
 *  the painter owns the page geometry each axis resolves against. Wrap modes
 *  that keep the box out of the text flow (none, through's transparent
 *  interior) map to undefined. The wrap distances (w:anchor distL/T/R/B,
 *  floating.margins) thread through: zones and bands pad by them. The tight/
 *  through contour polygon scales out of Word's 21600×21600 wrap space onto
 *  the px extent (`widthPx`/`heightPx`, box-relative). */
function drawingAnchorOf(
  floating: unknown,
  widthPx = 0,
  heightPx = 0,
): {
  anchor: LayoutDrawingAnchor;
  wrap: "square" | "tight" | "topAndBottom" | undefined;
  wrapSide: LayoutDrawing["wrapSide"];
  contour: LayoutDrawing["contour"];
  behind: boolean | undefined;
  zIndex: number | undefined;
  distances: LayoutDrawing["distances"];
} {
  const f = isRecord(floating) ? floating : {};
  const anchor: LayoutDrawingAnchor = {
    horizontal: anchorAxis(f.horizontalPosition, H_RELATIVE, "column" as const, {
      left: "left",
      inside: "left",
      center: "center",
      right: "right",
      outside: "right",
    }),
    vertical: anchorAxis(f.verticalPosition, V_RELATIVE, "paragraph" as const, {
      top: "top",
      inside: "top",
      center: "center",
      bottom: "bottom",
      outside: "bottom",
    }),
  };
  const wrapType = isRecord(f.wrap) ? f.wrap.type : undefined;
  const wrap =
    wrapType === "square" || wrapType === "through"
      ? ("square" as const)
      : wrapType === "tight"
        ? ("tight" as const)
        : wrapType === "topAndBottom"
          ? ("topAndBottom" as const)
          : undefined;
  // ST_WrapSide: which side of the box takes text (square/tight only).
  const rawSide = isRecord(f.wrap) ? str(f.wrap.side) : undefined;
  const wrapSide =
    rawSide === "left" || rawSide === "right" || rawSide === "largest"
      ? rawSide
      : rawSide === "bothSides"
        ? ("both" as const)
        : undefined;
  // The wrapPolygon's points live in Word's 21600×21600 space, stretched
  // onto the extent box per axis (LibreOffice's GraphicImport does the same).
  const polygon =
    isRecord(f.wrap) && isRecord(f.wrap.polygon) && Array.isArray(f.wrap.polygon.points)
      ? f.wrap.polygon.points
      : undefined;
  const contour =
    polygon && polygon.length >= 3 && widthPx > 0 && heightPx > 0
      ? polygon
          .filter((p: unknown) => isRecord(p))
          .map((p: Rec) => ({
            x: ((num(p.x) ?? 0) / 21600) * widthPx,
            y: ((num(p.y) ?? 0) / 21600) * heightPx,
          }))
      : undefined;
  // Wrap distances: EMU (or a UniversalMeasure) per side → px. wrapNone never
  // reads them, but carrying them costs nothing and keeps round-trips honest.
  const margins = isRecord(f.margins) ? f.margins : undefined;
  const distPx = (v: unknown): number | undefined => {
    const emu = measureEmu(v);
    return emu != null ? emuToPx(emu) : undefined;
  };
  const distances =
    margins &&
    (margins.left != null || margins.top != null || margins.right != null || margins.bottom != null)
      ? {
          left: distPx(margins.left),
          top: distPx(margins.top),
          right: distPx(margins.right),
          bottom: distPx(margins.bottom),
        }
      : undefined;
  return {
    anchor,
    wrap,
    wrapSide,
    contour,
    // behindDoc keeps a shape in the behind-text paint layer; Word/WPS do not
    // additionally use that shape as a text exclusion when wrapping is set.
    behind: f.behindDocument === true || undefined,
    zIndex: typeof f.zIndex === "number" ? f.zIndex : undefined,
    distances,
  };
}

/** A standalone floating picture run (wp:anchor pic:pic, PictureOptions):
 *  one drawing whose single member is the image filling its own box. */
function projectFloatingPicture(pic: Rec, ctx: ProjectContext): LayoutDrawing | undefined {
  const tr = isRecord(pic.transformation) ? pic.transformation : {};
  const w = measureEmu(tr.width);
  const h = measureEmu(tr.height);
  if (w == null || h == null || w <= 0 || h <= 0) return undefined;
  const width = emuToPx(w);
  const height = emuToPx(h);
  const boxWidth = relativeExtentPx(pic.floating, "horizontal", width, ctx);
  const boxHeight = relativeExtentPx(pic.floating, "vertical", height, ctx);
  const { anchor, wrap, wrapSide, contour, behind, zIndex, distances } = drawingAnchorOf(
    pic.floating,
    boxWidth,
    boxHeight,
  );
  const crop = cropOf(pic);
  const adjust = pictureAdjustOf(pic);
  const line = outlineOf(pic.outline);
  return {
    anchor,
    width: boxWidth,
    height: boxHeight,
    wrap,
    wrapSide,
    ...(contour ? { contour } : {}),
    behind,
    ...(zIndex != null ? { zIndex } : {}),
    distances,
    ...(typeof tr.rotation === "number" && tr.rotation ? { rotation: tr.rotation } : {}),
    ...(tr.flipHorizontal === true ? { flipH: true } : {}),
    ...(tr.flipVertical === true ? { flipV: true } : {}),
    // A srcRect-cropped metafile replay reaches past the extent — flag it so
    // the painter clips (GDI playback semantics); the flat member never does.
    ...(crop ? { clipMembers: true } : {}),
    // A metafile picture expands into its vector replay (the srcRect crop
    // folds into the replay's frame mapping); anything else stays one flat
    // member with the crop on the raster source.
    members: metafileMembers(pic, boxWidth, boxHeight, crop) ?? [
      {
        kind: "picture",
        x: 0,
        y: 0,
        width: boxWidth,
        height: boxHeight,
        src: pictureSrc(pic as { type?: unknown; data?: unknown }),
        crop,
        ...(adjust?.filter ? { filter: adjust.filter } : {}),
        ...(adjust?.opacity != null ? { opacity: adjust.opacity } : {}),
        ...(adjust?.shadow ? { shadow: adjust.shadow } : {}),
        ...(line ? { line } : {}),
      },
    ],
  };
}

/** A standalone floating wps shape run (WpsShapeOptions): the same member
 *  projection a wps child inside a wpg group gets, anchored to the
 *  paragraph in its own one-member drawing. */
function projectWpsShapeRun(wps: Rec, ctx: ProjectContext): LayoutDrawing | undefined {
  const tr = isRecord(wps.transformation) ? wps.transformation : {};
  const w = measureEmu(tr.width);
  const h = measureEmu(tr.height);
  if (w == null || h == null || w <= 0 || h <= 0) return undefined;
  const width = relativeExtentPx(wps.floating, "horizontal", emuToPx(w), ctx);
  const height = relativeExtentPx(wps.floating, "vertical", emuToPx(h), ctx);
  const members = wpsMemberOf(wps, 0, 0, width, height, ctx);
  if (members.length === 0) return undefined;
  const { anchor, wrap, wrapSide, contour, behind, zIndex, distances } = drawingAnchorOf(
    wps.floating,
    width,
    height,
  );
  return {
    anchor,
    width,
    height,
    members,
    wrap,
    wrapSide,
    ...(contour ? { contour } : {}),
    behind,
    ...(zIndex != null ? { zIndex } : {}),
    distances,
    ...(typeof tr.rotation === "number" && tr.rotation ? { rotation: tr.rotation } : {}),
    ...(tr.flipHorizontal === true ? { flipH: true } : {}),
    ...(tr.flipVertical === true ? { flipV: true } : {}),
  };
}

/** One chart run (ChartOptions flattened on attrs.chart) → a single-member
 *  drawing. The chart paints inside its extent box; the anchor spec resolves
 *  exactly like a shape's (floating) or stays inline (the inline-picture
 *  path handles that — here only the floating arm projects). */
function projectChartRun(chart: Rec, ctx: ProjectContext): LayoutDrawing | undefined {
  const tr = isRecord(chart.transformation) ? chart.transformation : {};
  const w = measureEmu(tr.width);
  const h = measureEmu(tr.height);
  if (w == null || h == null || w <= 0 || h <= 0) return undefined;
  if (!isRecord(chart.floating)) return undefined;
  const width = relativeExtentPx(chart.floating, "horizontal", emuToPx(w), ctx);
  const height = relativeExtentPx(chart.floating, "vertical", emuToPx(h), ctx);
  const { anchor, wrap, wrapSide, contour, behind, zIndex, distances } = drawingAnchorOf(
    chart.floating,
    width,
    height,
  );
  return {
    anchor,
    width,
    height,
    members: [
      {
        kind: "chart",
        x: 0,
        y: 0,
        width,
        height,
        chart: resolveChartColors(chart, {
          themeColors: ctx.themeColors,
          colorMapping: isRecord(chart.colorMappingOverride)
            ? chart.colorMappingOverride
            : undefined,
        }),
      },
    ],
    wrap,
    wrapSide,
    ...(contour ? { contour } : {}),
    behind,
    ...(zIndex != null ? { zIndex } : {}),
    distances,
    ...(typeof tr.rotation === "number" && tr.rotation ? { rotation: tr.rotation } : {}),
    ...(tr.flipHorizontal === true ? { flipH: true } : {}),
    ...(tr.flipVertical === true ? { flipV: true } : {}),
  };
}

function projectChartExRun(chartEx: Rec, ctx: ProjectContext): LayoutDrawing | undefined {
  const transformation = isRecord(chartEx.transformation) ? chartEx.transformation : {};
  const width = measureEmu(transformation.width);
  const height = measureEmu(transformation.height);
  if (width == null || height == null || width <= 0 || height <= 0) return undefined;
  if (!isRecord(chartEx.floating)) return undefined;
  const widthPx = relativeExtentPx(chartEx.floating, "horizontal", emuToPx(width), ctx);
  const heightPx = relativeExtentPx(chartEx.floating, "vertical", emuToPx(height), ctx);
  const { anchor, wrap, wrapSide, contour, behind, zIndex, distances } = drawingAnchorOf(
    chartEx.floating,
    widthPx,
    heightPx,
  );
  const resolvedChartEx = resolveChartColors(chartEx, {
    themeColors: ctx.themeColors,
    colorMapping: isRecord(chartEx.colorMappingOverride)
      ? chartEx.colorMappingOverride
      : isRecord(chartEx.colorMapping)
        ? chartEx.colorMapping
        : undefined,
  });
  return {
    anchor,
    width: widthPx,
    height: heightPx,
    members: [
      { kind: "chartEx", x: 0, y: 0, width: widthPx, height: heightPx, chartEx: resolvedChartEx },
    ],
    wrap,
    wrapSide,
    ...(contour ? { contour } : {}),
    behind,
    ...(zIndex != null ? { zIndex } : {}),
    distances,
    ...(typeof transformation.rotation === "number" && transformation.rotation
      ? { rotation: transformation.rotation }
      : {}),
    ...(transformation.flipHorizontal === true ? { flipH: true } : {}),
    ...(transformation.flipVertical === true ? { flipV: true } : {}),
  };
}

/** Collect the anchored drawing runs of one paragraph (top level and one
 *  nested run level — a drawing rides its own w:r): wpg groups, wps shapes,
 *  charts, floating pictures, and absolute VML groups. Non-floating pictures
 *  stay inline atoms. */
export function projectDrawings(runs: readonly unknown[], ctx: ProjectContext): LayoutDrawing[] {
  const out: LayoutDrawing[] = [];
  const each = (run: Rec): void => {
    const drawingHidden = (value: unknown): boolean => {
      if (!isRecord(value)) return false;
      return (
        (isRecord(value.floating) && value.floating.hidden === true) ||
        (isRecord(value.altText) && value.altText.hidden === true) ||
        (isRecord(value.docProperties) && value.docProperties.hidden === true)
      );
    };
    if (isRecord(run.wpgGroup)) {
      if (drawingHidden(run.wpgGroup)) return;
      const d = projectDrawing(run.wpgGroup, ctx);
      if (d) out.push(d);
    }
    if (isRecord(run.wordprocessingCanvas)) {
      if (drawingHidden(run.wordprocessingCanvas)) return;
      const d = projectDrawing(run.wordprocessingCanvas, ctx);
      if (d) out.push(d);
    }
    if (isRecord(run.smartArt)) {
      if (drawingHidden(run.smartArt)) return;
      const smartArt = run.smartArt;
      const transformation = isRecord(smartArt.transformation) ? smartArt.transformation : {};
      const width = measureEmu(transformation.width);
      const height = measureEmu(transformation.height);
      if (width != null && height != null && isRecord(smartArt.floating)) {
        const widthPx = relativeExtentPx(smartArt.floating, "horizontal", emuToPx(width), ctx);
        const heightPx = relativeExtentPx(smartArt.floating, "vertical", emuToPx(height), ctx);
        const { anchor, wrap, wrapSide, contour, behind, zIndex, distances } = drawingAnchorOf(
          smartArt.floating,
          widthPx,
          heightPx,
        );
        out.push({
          anchor,
          width: widthPx,
          height: heightPx,
          members: [smartArtMemberOf(smartArt, widthPx, heightPx)].filter(
            (member): member is LayoutDrawingMember => member != null,
          ),
          wrap,
          wrapSide,
          ...(contour ? { contour } : {}),
          behind,
          ...(zIndex != null ? { zIndex } : {}),
          distances,
          ...(typeof transformation.rotation === "number" && transformation.rotation
            ? { rotation: transformation.rotation }
            : {}),
          ...(transformation.flipHorizontal === true ? { flipH: true } : {}),
          ...(transformation.flipVertical === true ? { flipV: true } : {}),
        });
      }
    }
    if (isRecord(run.wpsShape)) {
      if (drawingHidden(run.wpsShape)) return;
      const d = projectWpsShapeRun(run.wpsShape, ctx);
      if (d) out.push(d);
    }
    if (isRecord(run.chart)) {
      if (drawingHidden(run.chart)) return;
      const d = projectChartRun(run.chart, ctx);
      if (d) out.push(d);
    }
    if (isRecord(run.chartEx)) {
      if (drawingHidden(run.chartEx)) return;
      const d = projectChartExRun(run.chartEx, ctx);
      if (d) out.push(d);
    }
    if (isRecord(run.picture) && isRecord(run.picture.floating)) {
      if (drawingHidden(run.picture)) return;
      const d = projectFloatingPicture(run.picture, ctx);
      if (d) out.push(d);
    }
    if (isRecord(run.pict)) {
      const d = projectVmlFloating(run.pict) ?? projectVmlGroup(run.pict);
      if (d) out.push(d);
    }
  };
  for (const run of runs) {
    if (!isRecord(run)) continue;
    each(run);
    if (Array.isArray(run.children)) {
      for (const inner of run.children) if (isRecord(inner)) each(inner);
    }
  }
  return out;
}

/** A VML CSS length in projection px; parsed group styles keep points as
 *  strings, while child styles keep raw group-coordinate numbers. */
function cssLength(value: unknown): number | undefined {
  const match = /^(-?[\d.]+)(pt|in|cm|mm|px)$/.exec(typeof value === "string" ? value : "");
  if (!match) return undefined;
  const amount = Number(match[1] ?? 0);
  const points =
    match[2] === "in"
      ? amount * 72
      : match[2] === "cm"
        ? amount / 0.3527777778
        : match[2] === "mm"
          ? amount / 3.527777778
          : match[2] === "px"
            ? amount * 0.75
            : amount;
  return ptToPx(points);
}

function vmlTextParagraphs(value: unknown): LayoutParagraph[] {
  return vmlTextBlocks(value).map(({ runs }) => ({
    kind: "paragraph",
    inline: runs.map((run) => ({
      kind: "text",
      text: run.text,
      style: {
        family: {},
        sizePx: run.sizePx ?? ptToPx(11),
        ...(run.bold ? { bold: true } : {}),
        ...(run.italic ? { italic: true } : {}),
        ...(run.underline ? { underline: true } : {}),
        ...(run.color ? { color: run.color } : {}),
      },
    })),
    align: "left",
  }));
}

/** The VML shape behind a standalone text container, if one is present. */
function vmlTextboxShape(value: unknown): Rec | undefined {
  if (!isRecord(value)) return undefined;
  for (const candidate of [value.shape, value.rect, value.roundrect, value.oval]) {
    if (isRecord(candidate) && isRecord(candidate.textbox)) return candidate;
  }
  return undefined;
}

/** A standalone absolute `v:shape`/`v:roundrect`/`v:oval` with a textbox.
 *  Word anchors it to the hosting paragraph's column/text axes; the CSS
 *  margins are the anchor offsets and the extent is the text container. */
function projectVmlFloating(pict: Rec): LayoutDrawing | undefined {
  const leaf = Array.isArray(pict.children)
    ? pict.children
        .map((child) => (isRecord(child) ? child : undefined))
        .find((child) => child != null && vmlTextboxShape(child) != null)
    : undefined;
  if (leaf == null) return undefined;
  const shape = vmlTextboxShape(leaf)!;
  const style = isRecord(shape.style) ? shape.style : {};
  const position = str(style.position)?.toLowerCase();
  if (position != null && position !== "absolute") return undefined;
  const width = cssLength(style.width);
  const height = cssLength(style.height);
  const textBlocks = vmlTextParagraphs(shape);
  const image = vmlTextboxPicture(shape);
  const media = Array.isArray(pict.media)
    ? pict.media.filter((item): item is Rec => isRecord(item))
    : [];
  const imageSource = image
    ? pictureSrc(
        media.find((item) => item.fileName === image.relationship.replace(/^\{|\}$/g, "")) ?? {},
      )
    : undefined;
  if (width == null || height == null || (textBlocks.length === 0 && !image)) return undefined;
  const preset = isRecord(leaf.oval) ? "ellipse" : isRecord(leaf.roundrect) ? "roundRect" : "rect";
  const member: LayoutDrawingMember = {
    kind: "textBox",
    x: 0,
    y: 0,
    width,
    height,
    preset,
    ...(shape.filled === false
      ? {}
      : { fill: str(shape.fillcolor)?.replace(/^#/, "") ?? "FFFFFF" }),
    ...(shape.stroked === false
      ? {}
      : {
          line: {
            px: ptToPx(0.75),
            color: str(shape.strokecolor)?.replace(/^#/, "") ?? "000000",
          },
        }),
    insets: {
      left: ptToPx(7.2),
      top: ptToPx(3.6),
      right: ptToPx(7.2),
      bottom: ptToPx(3.6),
    },
    blocks: [
      ...(image
        ? [
            {
              kind: "paragraph" as const,
              inline: [
                {
                  kind: "picture" as const,
                  widthPx: image.widthEmu == null ? width : emuToPx(image.widthEmu),
                  heightPx: image.heightEmu == null ? height : emuToPx(image.heightEmu),
                  ...(imageSource ? { src: imageSource } : {}),
                },
              ],
              align: "center" as const,
            },
          ]
        : []),
      ...textBlocks,
    ],
  };
  const zIndex = num(style.zIndex);
  const wrapType = isRecord(shape.wrap) ? str(shape.wrap.type) : undefined;
  let wrap: "square" | "tight" | "topAndBottom" | undefined;
  if (wrapType === "square" || wrapType === "through") wrap = "square";
  else if (wrapType === "tight") wrap = "tight";
  else if (wrapType === "topAndBottom") wrap = "topAndBottom";
  else if (image != null && textBlocks.length === 0) wrap = "topAndBottom";
  return {
    anchor: {
      horizontal: { relative: "column", offsetPx: cssLength(style.marginLeft) ?? 0 },
      vertical: { relative: "paragraph", offsetPx: cssLength(style.marginTop) ?? 0 },
    },
    width,
    height,
    members: [member],
    wrap,
    ...(zIndex == null ? {} : { zIndex }),
  };
}

/** Project common inline VML children into the same member channel used by
 * DrawingML pictures. Inline VML has no independent anchor box, so the
 * returned extent is the union of its child style rectangles. */
export function projectVmlInline(
  pict: Rec,
): { widthPx: number; heightPx: number; members: LayoutDrawingMember[] } | undefined {
  if (!Array.isArray(pict.children)) return undefined;
  if (
    pict.children.some(
      (child) =>
        isRecord(child) &&
        ("group" in child ||
          Object.values(child).some((value) => isRecord(value) && "textbox" in value)),
    )
  ) {
    return undefined;
  }
  const members: LayoutDrawingMember[] = [];
  let widthPx = 0;
  let heightPx = 0;
  const media = Array.isArray(pict.media)
    ? pict.media.filter((item): item is Rec => isRecord(item))
    : [];
  for (const child of pict.children) {
    if (!isRecord(child)) continue;
    const entry = Object.entries(child).find(
      ([name, value]) => name !== "shapetype" && isRecord(value),
    );
    const shapeType = entry?.[0];
    const leaf = isRecord(entry?.[1]) ? entry[1] : undefined;
    const style = isRecord(leaf?.style) ? leaf.style : undefined;
    if (!leaf || !style) continue;
    const width = cssLength(style.width);
    const height = cssLength(style.height);
    if (width == null || height == null || width <= 0 || height <= 0) continue;
    const x = cssLength(style.left) ?? 0;
    const y = cssLength(style.top) ?? 0;
    const common = { x, y, width, height };
    widthPx = Math.max(widthPx, x + width);
    heightPx = Math.max(heightPx, y + height);
    const textBlocks = vmlTextParagraphs(leaf);
    if (textBlocks.length > 0) {
      members.push({
        kind: "textBox",
        ...common,
        insets: {
          left: ptToPx(7.2),
          top: ptToPx(3.6),
          right: ptToPx(7.2),
          bottom: ptToPx(3.6),
        },
        blocks: textBlocks,
      });
      continue;
    }
    if (shapeType === "image") {
      const imageData = isRecord(leaf.imagedata) ? leaf.imagedata : undefined;
      const relationship = str(imageData?.relationshipId)?.replace(/^\{|\}$/g, "");
      const image = media.find((item) => item.fileName === relationship);
      members.push({
        kind: "picture",
        ...common,
        ...(image ? { src: pictureSrc(image) } : {}),
      });
      continue;
    }
    const member = vmlPaint(shapeType, leaf, common);
    if (member) members.push(member);
  }
  return members.length > 0 && widthPx > 0 && heightPx > 0
    ? { widthPx, heightPx, members }
    : undefined;
}

function commaPair(value: unknown): [number, number] | undefined {
  if (typeof value !== "string" && typeof value !== "number") return undefined;
  const [left, right] = String(value)
    .trim()
    .split(/[\s,]+/)
    .map(Number);
  return Number.isFinite(left) && Number.isFinite(right) ? [left, right] : undefined;
}

function vmlPoint(value: unknown): [number, number] | undefined {
  if (typeof value !== "string") return undefined;
  const pair = value
    .trim()
    .split(/[\s,]+/)
    .map(Number);
  return pair.length === 2 && pair.every(Number.isFinite) ? [pair[0]!, pair[1]!] : undefined;
}

function vmlCoordinateSize(value: unknown): [number, number] {
  const pair = commaPair(value);
  return pair && pair[0] !== 0 && pair[1] !== 0 ? pair : [21600, 21600];
}

function vmlColor(value: unknown): string | undefined {
  if (typeof value !== "string") return undefined;
  const color = value.trim().replace(/^#/, "");
  return /^[\da-f]{6}$/i.test(color) ? color.toUpperCase() : undefined;
}

function vmlOpacity(value: unknown): number | undefined {
  if (typeof value !== "string") return undefined;
  const match = /^\s*(-?[\d.]+)(%)?\s*$/.exec(value);
  if (!match) return undefined;
  const amount = Number(match[1]);
  return Math.max(0, Math.min(1, match[2] ? amount / 100 : amount));
}

function vmlShadow(value: unknown): LayoutDrawingShadow | undefined {
  if (!isRecord(value) || value.on === false || value.on === "false" || value.on === "f") {
    return undefined;
  }
  const offset = typeof value.offset === "string" ? value.offset.split(/[\s,]+/) : [];
  const x =
    cssLength(offset[0]) ?? (Number.isFinite(Number(offset[0])) ? ptToPx(Number(offset[0])) : 0);
  const y =
    cssLength(offset[1]) ?? (Number.isFinite(Number(offset[1])) ? ptToPx(Number(offset[1])) : 0);
  const color = vmlColor(value.color);
  const opacity = vmlOpacity(value.opacity);
  if (!x && !y && !color) return undefined;
  return { x, y, blur: 0, ...(color ? { color } : {}), ...(opacity == null ? {} : { opacity }) };
}

function vmlPath(
  shapeType: string | undefined,
  leaf: Rec,
  width: number,
  height: number,
  coordinateSize: [number, number],
  inheritedCoordinateSize: boolean,
): string | undefined {
  const [spaceWidth, spaceHeight] = coordinateSize;
  const sx = width / spaceWidth;
  const sy = height / spaceHeight;
  const pointText = (point: [number, number]): string => `${point[0] * sx} ${point[1] * sy}`;
  if (shapeType === "polyline" && typeof leaf.points === "string") {
    const points = leaf.points.match(
      /[-+]?(?:\d*\.\d+|\d+\.?\d*)(?:e[-+]?\d+)?\s*,\s*[-+]?(?:\d*\.\d+|\d+\.?\d*)(?:e[-+]?\d+)?/gi,
    );
    const parsed = points
      ?.map(vmlPoint)
      .filter((point): point is [number, number] => point != null);
    if (parsed && parsed.length > 1) {
      // Older Word exporters put the canonical 21600-space points in a VML
      // child even when the group advertises a smaller coordsize. Preserve
      // that established projection when the points clearly exceed the
      // inherited coordinate space; valid in-range children still use the
      // group's coordsize.
      const maxX = Math.max(...parsed.map(([x]) => Math.abs(x)));
      const maxY = Math.max(...parsed.map(([, y]) => Math.abs(y)));
      const effective =
        inheritedCoordinateSize && (maxX > spaceWidth || maxY > spaceHeight)
          ? ([21600, 21600] as [number, number])
          : coordinateSize;
      const scaled = (point: [number, number]): string =>
        `${(point[0] / effective[0]) * width} ${(point[1] / effective[1]) * height}`;
      return `M ${parsed.map(scaled).join(" L ")}`;
    }
  }
  if (shapeType === "curve") {
    const from = vmlPoint(leaf.from);
    const control1 = vmlPoint(leaf.control1);
    const control2 = vmlPoint(leaf.control2);
    const to = vmlPoint(leaf.to);
    if (from && control1 && control2 && to) {
      return `M ${pointText(from)} C ${pointText(control1)} ${pointText(control2)} ${pointText(to)}`;
    }
  }
  if (shapeType === "arc") {
    const startAngle = num(leaf.startAngle);
    const endAngle = num(leaf.endAngle);
    if (startAngle != null && endAngle != null) {
      const start = (startAngle * Math.PI) / 180;
      let sweep = ((endAngle - startAngle) * Math.PI) / 180;
      if (sweep > Math.PI * 2) sweep = Math.PI * 2;
      if (sweep < -Math.PI * 2) sweep = -Math.PI * 2;
      const rx = spaceWidth / 2;
      const ry = spaceHeight / 2;
      const x = rx + rx * Math.cos(start);
      const y = ry + ry * Math.sin(start);
      const segments = arcToSegments(x, y, rx, ry, start, sweep);
      return `M ${x * sx} ${y * sy}${segments
        .map(
          (segment) =>
            ` C ${segment.c1x * sx} ${segment.c1y * sy} ${segment.c2x * sx} ${segment.c2y * sy} ${segment.x * sx} ${segment.y * sy}`,
        )
        .join("")}`;
    }
  }
  return undefined;
}

function vmlPaint(
  shapeType: string | undefined,
  leaf: Rec,
  common: { x: number; y: number; width: number; height: number },
  inheritedCoordinateSize?: [number, number],
): LayoutDrawingMember | undefined {
  const fillNode = isRecord(leaf.fill) ? leaf.fill : undefined;
  const strokeNode = isRecord(leaf.stroke) ? leaf.stroke : undefined;
  const fill =
    leaf.filled === false ||
    leaf.filled === "false" ||
    leaf.filled === "f" ||
    fillNode?.on === false ||
    fillNode?.on === "f"
      ? undefined
      : vmlColor(fillNode?.color ?? leaf.fillcolor);
  const fillOpacity = vmlOpacity(fillNode?.opacity ?? leaf.opacity);
  const strokeWeight = str(strokeNode?.weight ?? leaf.strokeweight);
  const strokeMatch = /^\s*([\d.]+)(pt|px|in|cm|mm)?\s*$/.exec(strokeWeight ?? "1pt");
  const strokeValue = Number(strokeMatch?.[1] ?? 1);
  const strokePx =
    strokeMatch?.[2] === "px"
      ? strokeValue
      : (cssLength(`${strokeValue}${strokeMatch?.[2] ?? "pt"}`) ?? ptToPx(strokeValue));
  const strokeColor = vmlColor(strokeNode?.color ?? leaf.strokecolor);
  const line =
    leaf.stroked === false ||
    leaf.stroked === "false" ||
    leaf.stroked === "f" ||
    strokeNode?.on === false ||
    strokeNode?.on === "f"
      ? undefined
      : ({
          px: strokePx,
          ...(strokeColor ? { color: strokeColor } : {}),
        } satisfies LayoutDrawingLine);
  const rotation = isRecord(leaf.style) ? num(leaf.style.rotation) : undefined;
  const shadow = vmlShadow(leaf.shadow);
  const preset =
    shapeType === "oval"
      ? "ellipse"
      : shapeType === "roundrect"
        ? "roundRect"
        : shapeType === "rect" || shapeType === "shape"
          ? "rect"
          : undefined;
  const d = vmlPath(
    shapeType,
    leaf,
    common.width,
    common.height,
    leaf.coordsize == null
      ? (inheritedCoordinateSize ?? [21600, 21600])
      : vmlCoordinateSize(leaf.coordsize),
    leaf.coordsize == null && inheritedCoordinateSize != null,
  );
  if (d) {
    return {
      kind: "path",
      ...common,
      d,
      ...(fill ? { fill, ...(fillOpacity == null ? {} : { opacity: fillOpacity }) } : {}),
      ...(line ? { line } : {}),
      ...(shadow ? { shadow } : {}),
      ...(rotation ? { rotation } : {}),
    };
  }
  if (shapeType === "line") {
    return {
      kind: "path",
      ...common,
      d: linePathData(common.width, common.height),
      ...(line ? { line } : {}),
    };
  }
  if (!preset) return undefined;
  return {
    kind: "shape",
    ...common,
    preset,
    ...(fill ? { fill, ...(fillOpacity == null ? {} : { opacity: fillOpacity }) } : {}),
    ...(line ? { line } : {}),
    ...(shadow ? { shadow } : {}),
    ...(rotation ? { rotation } : {}),
  };
}

/** `v:pict > v:group` → one floating drawing. The group's CSS extent is the
 *  drawing box; `coordorigin`/`coordsize` map every child style rectangle
 *  into that box. Textboxes become real layout text boxes so legacy callout
 *  content participates in projection instead of leaking into body flow. */
function projectVmlGroup(pict: Rec): LayoutDrawing | undefined {
  const group = Array.isArray(pict.children)
    ? pict.children.find((child) => isRecord(child) && isRecord(child.group))?.group
    : undefined;
  if (!isRecord(group)) return undefined;
  const style = isRecord(group.style) ? group.style : {};
  const width = cssLength(style.width);
  const height = cssLength(style.height);
  const origin = commaPair(group.coordorigin) ?? [0, 0];
  const extent = commaPair(group.coordsize);
  if (width == null || height == null || extent == null || extent[0] <= 0 || extent[1] <= 0) {
    return undefined;
  }
  const [originX, originY] = origin;
  const [extentWidth, extentHeight] = extent;

  const members: LayoutDrawingMember[] = [];
  for (const child of Array.isArray(group.children) ? group.children : []) {
    if (!isRecord(child)) continue;
    const entry = Object.entries(child).find(
      ([name, value]) => name !== "shapetype" && isRecord(value) && isRecord(value.style),
    );
    const shapeType = entry?.[0];
    const leaf = isRecord(entry?.[1]) ? entry[1] : undefined;
    const childStyle = isRecord(leaf?.style) ? leaf.style : undefined;
    if (!isRecord(leaf) || !isRecord(childStyle)) continue;
    const position = commaPair(
      [childStyle.left, childStyle.top]
        .map((value) =>
          typeof value === "string" || typeof value === "number" ? String(value) : "",
        )
        .join(","),
    ) ?? [0, 0];
    const size = commaPair(
      [childStyle.width, childStyle.height]
        .map((value) =>
          typeof value === "string" || typeof value === "number" ? String(value) : "",
        )
        .join(","),
    );
    if (!size) continue;
    const [left, top] = position;
    const [childWidth, childHeight] = size;
    if (childWidth == null || childHeight == null) continue;
    const x = ((left - originX) / extentWidth) * width;
    const y = ((top - originY) / extentHeight) * height;
    const common = {
      x,
      y,
      width: (childWidth / extentWidth) * width,
      height: (childHeight / extentHeight) * height,
    };
    const textBlocks = vmlTextParagraphs(leaf);
    if (textBlocks.length > 0) {
      members.push({
        kind: "textBox",
        ...common,
        insets: {
          left: ptToPx(7.2),
          top: ptToPx(3.6),
          right: ptToPx(7.2),
          bottom: ptToPx(3.6),
        },
        blocks: textBlocks,
      });
      continue;
    }
    const member = vmlPaint(shapeType, leaf, common, vmlCoordinateSize(group.coordsize));
    if (member) members.push(member);
  }
  if (members.length === 0) return undefined;
  return {
    anchor: {
      horizontal: { relative: "column", offsetPx: cssLength(style.marginLeft) ?? 0 },
      vertical: { relative: "paragraph", offsetPx: cssLength(style.marginTop) ?? 0 },
    },
    width,
    height,
    members,
    ...(num(style.zIndex) == null ? {} : { zIndex: num(style.zIndex) }),
  };
}
