// Line (p:sp) and connector (p:cxnSp) projection: endpoints to a box-diagonal
// path (direction carried), bent presets expanded through the evaluator.

import {
  lineEndMembersOf,
  outerShadowOf,
  presetShapePaths,
  solidFillOf,
} from "@docen/core/geometry";
import type { LayoutDrawingMember } from "@docen/layout";
import type { GeometryGuide } from "@office-open/core";
import type { ConnectorOptions, LineShapeOptions } from "@office-open/pptx";

import { effectPayloadOf } from "./effect-payload";
import { STRAIGHT_PRESETS, emuOf, type Xform } from "./geometry";
import { outlineLineOf, styleOutlineOf } from "./shape-fill";
import type { TextFieldContext } from "./text";

export function endpointMembers(
  o: LineShapeOptions | ConnectorOptions,
  t: Xform,
  childPath: readonly number[] | undefined,
  g: { preset?: string; adjustments?: readonly GeometryGuide[] },
  context: TextFieldContext = {},
): LayoutDrawingMember[] {
  const x1 = emuOf(o.x1);
  const y1 = emuOf(o.y1);
  const x2 = emuOf(o.x2);
  const y2 = emuOf(o.y2);
  const x = t.sx * Math.min(x1, x2) + t.dx;
  const y = t.sy * Math.min(y1, y2) + t.dy;
  const w = t.sx * Math.abs(x2 - x1);
  const h = t.sy * Math.abs(y2 - y1);
  const outline = styleOutlineOf(o.properties?.outline, o.style?.lineReference, context);
  const line = outlineLineOf(outline, w, h, context);
  const fill = solidFillOf(o.properties?.fill);
  const shadow = outerShadowOf(effectPayloadOf(o.properties));
  const rotation = typeof o.rotation === "number" ? o.rotation : 0;
  const center = { x: x + w / 2, y: y + h / 2 };
  const p = (v: number): string => String(Math.round(v * 100) / 100);
  // Endpoints carry the direction (parse resolved the xfrm flips into them):
  // the segment runs between the corners the endpoints sit on.
  const lx1 = x1 <= x2 ? 0 : w;
  const ly1 = y1 <= y2 ? 0 : h;
  const d = `M ${p(lx1)} ${p(ly1)} L ${p(w - lx1)} ${p(h - ly1)}`;
  const cp = () => (childPath ? { childPath } : {});
  const flips = () => ({
    ...(x1 > x2 ? { flipH: true } : {}),
    ...(y1 > y2 ? { flipV: true } : {}),
  });

  // A bent/elbow connector expands through the evaluator. Its normalized
  // path runs (0,0)→(w,h); reversed endpoint pairs become mirrors.
  const outlines =
    g.preset && !STRAIGHT_PRESETS.has(g.preset)
      ? presetShapePaths(g.preset, w, h, g.adjustments)
      : undefined;
  if (outlines) {
    return outlines.map((part) =>
      rotateMember(
        {
          kind: "path",
          x,
          y,
          width: w,
          height: h,
          d: part.d,
          ...flips(),
          ...(part.fill && fill ? { fill } : {}),
          ...(part.stroke && line ? { line } : {}),
          ...(shadow ? { shadow } : {}),
          ...cp(),
        },
        center,
        rotation,
      ),
    );
  }
  return [
    rotateMember(
      {
        kind: "path",
        x,
        y,
        width: w,
        height: h,
        d,
        ...(line ? { line } : {}),
        ...(shadow ? { shadow } : {}),
        ...cp(),
      },
      center,
      rotation,
    ),
    ...lineEndMembersOf(line, lx1, ly1, w - lx1, h - ly1).map((m) =>
      rotateMember(
        {
          ...m,
          x: m.x + x,
          y: m.y + y,
          ...cp(),
        },
        center,
        rotation,
      ),
    ),
  ];
}

function rotateMember(
  member: LayoutDrawingMember,
  center: { x: number; y: number },
  rotation: number,
): LayoutDrawingMember {
  if (!rotation) return member;
  const radians = (rotation * Math.PI) / 180;
  const memberCenter = { x: member.x + member.width / 2, y: member.y + member.height / 2 };
  const dx = memberCenter.x - center.x;
  const dy = memberCenter.y - center.y;
  return {
    ...member,
    x: center.x + dx * Math.cos(radians) - dy * Math.sin(radians) - member.width / 2,
    y: center.y + dx * Math.sin(radians) + dy * Math.cos(radians) - member.height / 2,
    rotation: (member.rotation ?? 0) + rotation,
  };
}
