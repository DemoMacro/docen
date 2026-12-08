// Slide-object hit-testing and geometry write-back over the source slide
// JSON. The projected members are paint-shaped (and an arrowed line emits
// several members per child), so addressing goes through the slide's own
// children instead: each paintable child contributes one hit box in
// slide-absolute px, and edits write the child's geometry fields back in
// EMU. Paintable = what the projection draws today (shape/picture/line/
// connector/group/table/chart/smartart/video/audio); unpainted variants stay
// unselectable until their painter lands.

import { measureEmu } from "@docen/core/geometry";
import { EMU_PER_PX, emuToPx } from "@docen/layout";
import {
  renderableChild,
  resizeTableGrid,
  type ProjectedSlideMember,
  type SlideChild,
  type SlideOptions,
} from "@docen/pptx";

import type { Box } from "../drawing/geometry";

/** One selectable top-level object: its slide-absolute box (plus spin) and
 *  the index into the slide's source children. */
export interface SlideHit {
  child: number;
  box: Box;
  /** Clockwise degrees about the box center (the overlay's rotate handle
   *  shows this angle). */
  rotation: number;
  segment?: { x1: number; y1: number; x2: number; y2: number };
  tolerance?: number;
}

/** Find the painted member produced by one source child, or by an exact
 *  nested child path. Geometry is deliberately not used as identity. */
export function projectedMemberAt<
  T extends Pick<ProjectedSlideMember, "sourceChildIndex" | "childPath">,
>(members: readonly T[], child: number, path?: readonly number[]): T | undefined {
  const expectedPath = path ? [child, ...path] : undefined;
  return members.find((member) => {
    if (expectedPath) {
      return (
        member.childPath?.length === expectedPath.length &&
        member.childPath.every((index, depth) => index === expectedPath[depth])
      );
    }
    return member.sourceChildIndex === child && member.childPath === undefined;
  });
}

/** A document-level keyboard event belongs to the editor whose shadow tree
 *  currently owns focus, not merely to any mounted presentation instance. */
export function presentationOwnsKeyboardEvent(event: KeyboardEvent, editor: HTMLElement): boolean {
  const root = editor.shadowRoot;
  const active = root?.activeElement;
  return Boolean(
    editor.ownerDocument.activeElement === editor &&
    event.composedPath().includes(editor) &&
    (!active || event.composedPath().includes(active)),
  );
}

/** A measure field to px (the projection's own conversion). */
const px = (v: unknown): number => emuToPx(measureEmu(v) ?? 0);

/** A px delta/size back to the integer EMU the stringify side emits. */
const emu = (v: number): number => Math.round(v * EMU_PER_PX);

/** The hit boxes for a slide's paintable children, in source order. */
export function slideHits(
  slide: Pick<SlideOptions, "children">,
  members: readonly ProjectedSlideMember[] = [],
): SlideHit[] {
  const hits: SlideHit[] = [];
  (slide.children ?? []).forEach((child, i) => {
    const nv =
      "shape" in child
        ? child.shape
        : "picture" in child
          ? child.picture
          : "line" in child
            ? child.line
            : "connector" in child
              ? child.connector
              : "group" in child
                ? child.group
                : "smartart" in child
                  ? child.smartart
                  : "video" in child
                    ? child.video
                    : "audio" in child
                      ? child.audio
                      : "ole" in child
                        ? child.ole
                        : "chart" in child
                          ? child.chart
                          : "table" in child
                            ? child.table
                            : "lockedCanvas" in child
                              ? child.lockedCanvas
                              : undefined;
    if (nv?.hidden === true) return;
    const box = childBox(child);
    if (!box) return;
    const target = renderableChild(child);
    const hit: SlideHit = { child: i, box, rotation: rotationOf(target) };
    if ("line" in target || "connector" in target) {
      const line = "line" in target ? target.line : target.connector;
      const x1 = px(line.x1);
      const y1 = px(line.y1);
      const x2 = px(line.x2);
      const y2 = px(line.y2);
      const width = members.reduce(
        (maximum, member) =>
          member.sourceChildIndex === i && "line" in member
            ? Math.max(maximum, member.line?.px ?? 0)
            : maximum,
        0,
      );
      hit.segment = { x1, y1, x2, y2 };
      hit.tolerance = Math.max(6, width / 2);
    }
    hits.push(hit);
  });
  return hits;
}

/** The topmost child whose box contains the slide-local point, or -1 —
 *  later children paint on top, so the scan runs tail-first. */
export function hitSlide(
  hits: readonly SlideHit[],
  x: number,
  y: number,
  accepts?: (child: number) => boolean,
): number {
  for (let i = hits.length - 1; i >= 0; i--) {
    const hit = hits[i]!;
    const contains = hit.segment
      ? segmentContains(hit.segment, hit.rotation, hit.tolerance ?? 6, x, y)
      : hitContains(hit.box, hit.rotation, x, y);
    if (contains && (!accepts || accepts(hit.child))) return hit.child;
  }
  return -1;
}

function segmentContains(
  segment: NonNullable<SlideHit["segment"]>,
  rotation: number,
  tolerance: number,
  x: number,
  y: number,
): boolean {
  const center = { x: (segment.x1 + segment.x2) / 2, y: (segment.y1 + segment.y2) / 2 };
  const rad = (-rotation * Math.PI) / 180;
  const dx = x - center.x;
  const dy = y - center.y;
  const point = {
    x: center.x + dx * Math.cos(rad) - dy * Math.sin(rad),
    y: center.y + dx * Math.sin(rad) + dy * Math.cos(rad),
  };
  const vx = segment.x2 - segment.x1;
  const vy = segment.y2 - segment.y1;
  const lengthSquared = vx * vx + vy * vy;
  const projection = lengthSquared
    ? Math.max(
        0,
        Math.min(1, ((point.x - segment.x1) * vx + (point.y - segment.y1) * vy) / lengthSquared),
      )
    : 0;
  return (
    Math.hypot(point.x - segment.x1 - projection * vx, point.y - segment.y1 - projection * vy) <=
    tolerance
  );
}

/** Undo the box's clockwise spin about its center before an AABB test. */
function hitContains(box: Box, rotation: number, x: number, y: number): boolean {
  if (!rotation) {
    return x >= box.x && x <= box.x + box.width && y >= box.y && y <= box.y + box.height;
  }
  const center = { x: box.x + box.width / 2, y: box.y + box.height / 2 };
  const rad = (-rotation * Math.PI) / 180;
  const dx = x - center.x;
  const dy = y - center.y;
  const localX = center.x + dx * Math.cos(rad) - dy * Math.sin(rad);
  const localY = center.y + dx * Math.sin(rad) + dy * Math.cos(rad);
  return (
    localX >= box.x &&
    localX <= box.x + box.width &&
    localY >= box.y &&
    localY <= box.y + box.height
  );
}

function childBox(child: SlideChild): Box | null {
  const target = renderableChild(child);
  // Lines and connectors address endpoints, not a transform: the box is
  // their bounding rectangle.
  if ("line" in target || "connector" in target) {
    const o = "line" in target ? target.line : target.connector;
    const x1 = px(o.x1);
    const y1 = px(o.y1);
    const x2 = px(o.x2);
    const y2 = px(o.y2);
    return {
      x: Math.min(x1, x2),
      y: Math.min(y1, y2),
      width: Math.abs(x2 - x1),
      height: Math.abs(y2 - y1),
    };
  }
  const t = transformOf(target);
  if (!t) return null;
  return { x: px(t.x), y: px(t.y), width: px(t.width), height: px(t.height) };
}

// ── write-back ──

/** Move a child by a px delta. Values normalize to EMU numbers — a source
 *  that parsed into a measure string re-lands as the integer EMU. */
export function offsetChild(child: SlideChild, dx: number, dy: number): void {
  const target = renderableChild(child);
  if ("line" in target || "connector" in target) {
    const o = "line" in target ? target.line : target.connector;
    o.x1 = emu(px(o.x1) + dx);
    o.y1 = emu(px(o.y1) + dy);
    o.x2 = emu(px(o.x2) + dx);
    o.y2 = emu(px(o.y2) + dy);
    return;
  }
  const t = transformOf(target);
  if (!t) return;
  t.x = emu(px(t.x) + dx);
  t.y = emu(px(t.y) + dy);
}

/** Resize a child to the dragged box. Lines keep their corner direction:
 *  each endpoint re-lands on the matching corner of the new box. */
export function resizeChild(child: SlideChild, box: Box): void {
  const target = renderableChild(child);
  if ("line" in target || "connector" in target) {
    const o = "line" in target ? target.line : target.connector;
    const sx = px(o.x1) <= px(o.x2) ? 0 : 1;
    const sy = px(o.y1) <= px(o.y2) ? 0 : 1;
    o.x1 = emu(box.x + sx * box.width);
    o.y1 = emu(box.y + sy * box.height);
    o.x2 = emu(box.x + (1 - sx) * box.width);
    o.y2 = emu(box.y + (1 - sy) * box.height);
    return;
  }
  if ("table" in target) resizeTableGrid(target.table, box.width, box.height);
  const t = transformOf(target);
  if (!t) return;
  t.x = emu(box.x);
  t.y = emu(box.y);
  t.width = emu(box.width);
  t.height = emu(box.height);
}

function transformOf(child: SlideChild):
  | {
      x?: unknown;
      y?: unknown;
      width?: unknown;
      height?: unknown;
      rotation?: number;
      flipHorizontal?: boolean;
      flipVertical?: boolean;
    }
  | undefined {
  if ("shape" in child) return child.shape;
  if ("picture" in child) return child.picture;
  if ("group" in child) return child.group;
  if ("table" in child) return child.table;
  if ("chart" in child) return child.chart;
  if ("smartart" in child) return child.smartart;
  if ("ole" in child) return child.ole;
  if ("video" in child) return child.video;
  if ("audio" in child) return child.audio;
  return undefined;
}

/** Whether the child carries a rotation field (a:xfrm @rot) — table and
 *  chart frames have none, so the rotate gesture must not write one. */
function rotatable(child: SlideChild): boolean {
  return "shape" in child || "picture" in child || "group" in child;
}

export function canRotateChild(child: SlideChild): boolean {
  return "line" in child || "connector" in child || rotatable(child);
}

/** The child's own spin in degrees (transform children only). */
export function rotationOf(child: SlideChild): number {
  if ("line" in child) return child.line.rotation ?? 0;
  if ("connector" in child) return child.connector.rotation ?? 0;
  return transformOf(child)?.rotation ?? 0;
}

/** Spin a child's box about its center by a degree delta. Transform
 *  children accumulate the spin; lines rotate their endpoints around the
 *  bounding-box center (the endpoint model has no angle of its own). */
export function rotateChild(child: SlideChild, delta: number): void {
  if ("line" in child || "connector" in child) {
    const o = "line" in child ? child.line : child.connector;
    const cx = (px(o.x1) + px(o.x2)) / 2;
    const cy = (px(o.y1) + px(o.y2)) / 2;
    const rad = (delta * Math.PI) / 180;
    const cos = Math.cos(rad);
    const sin = Math.sin(rad);
    const spin = (x: number, y: number): { x: number; y: number } => ({
      x: cx + (x - cx) * cos - (y - cy) * sin,
      y: cy + (x - cx) * sin + (y - cy) * cos,
    });
    const a = spin(px(o.x1), px(o.y1));
    const b = spin(px(o.x2), px(o.y2));
    o.x1 = emu(a.x);
    o.y1 = emu(a.y);
    o.x2 = emu(b.x);
    o.y2 = emu(b.y);
    return;
  }
  const t = transformOf(child);
  if (!t || !rotatable(child)) return;
  t.rotation = Math.round(((t.rotation ?? 0) + delta) * 100) / 100;
}

export function flipChild(child: SlideChild, axis: "horizontal" | "vertical"): void {
  const transform = transformOf(child);
  if (!transform || !rotatable(child)) return;
  if (axis === "horizontal") transform.flipHorizontal = !transform.flipHorizontal;
  else transform.flipVertical = !transform.flipVertical;
}

// ── undo snapshots ──

/** The child's addressable geometry fields, verbatim (EMU numbers or
 *  measure strings — restore writes them back untouched). */
export interface GeometrySnapshot {
  x?: unknown;
  y?: unknown;
  width?: unknown;
  height?: unknown;
  x1?: unknown;
  y1?: unknown;
  x2?: unknown;
  y2?: unknown;
  rotation?: number;
}

/** Copy the geometry fields an edit may touch. */
export function captureGeometry(child: SlideChild): GeometrySnapshot {
  if ("line" in child || "connector" in child) {
    const o = "line" in child ? child.line : child.connector;
    return { x1: o.x1, y1: o.y1, x2: o.x2, y2: o.y2 };
  }
  const t = transformOf(child);
  return t ? { x: t.x, y: t.y, width: t.width, height: t.height, rotation: t.rotation } : {};
}

/** Write a snapshot's fields back (the undo/redo leg). Snapshots hold the
 *  fields verbatim, so each write casts back to the field's own type. */
export function restoreGeometry(child: SlideChild, snap: GeometrySnapshot): void {
  if ("line" in child || "connector" in child) {
    const o = "line" in child ? child.line : child.connector;
    o.x1 = snap.x1 as typeof o.x1;
    o.y1 = snap.y1 as typeof o.y1;
    o.x2 = snap.x2 as typeof o.x2;
    o.y2 = snap.y2 as typeof o.y2;
    return;
  }
  const t = transformOf(child);
  if (!t) return;
  t.x = snap.x as typeof t.x;
  t.y = snap.y as typeof t.y;
  t.width = snap.width as typeof t.width;
  t.height = snap.height as typeof t.height;
  t.rotation = snap.rotation;
}
