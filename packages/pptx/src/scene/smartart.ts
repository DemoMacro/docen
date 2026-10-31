// Graphic-frame SmartArt (p:graphicFrame dgm:relIds) projection: the frame
// plus the parsed node tree and layout family. The full DGM layout engine is
// a later batch; the painter consumes this normalized fallback payload.

import type { LayoutDrawingMember } from "@docen/layout";
import type {
  DataModelConnectionOptions,
  DataModelPointMemberOptions,
  DataModelPointOptions,
  TreeNode,
} from "@office-open/core/smartart";
import type { SmartArtOptions } from "@office-open/pptx";
import { parse as parseXml } from "@office-open/xml";
import type { Element } from "@office-open/xml";

import { emuOf, type Xform } from "./geometry";

function isDataModelPoint(value: DataModelPointMemberOptions): value is DataModelPointOptions {
  return !("choices" in value);
}

function dataModelTextOf(point: DataModelPointOptions): string {
  if (point.text) return point.text;
  const body = point.textBody;
  if (body?.text) return body.text;
  return (body?.paragraphs ?? [])
    .map((paragraph) =>
      typeof paragraph === "string"
        ? paragraph
        : (paragraph.children ?? [])
            .map((run) => (typeof run === "object" && "text" in run ? (run.text ?? "") : ""))
            .join(""),
    )
    .join("");
}

function dataModelPointsOf(
  members: readonly DataModelPointMemberOptions[],
): DataModelPointOptions[] {
  return members
    .flatMap((member) =>
      isDataModelPoint(member)
        ? [member]
        : [member.choices[0]?.point ?? member.fallback ?? undefined],
    )
    .filter((point): point is DataModelPointOptions => point != null);
}

/** Derive the painter's editable tree when only the complete 0.15 data model
 *  is present (the common parsed form; authoring may supply nodes directly). */
function dataModelNodesOf(
  points: readonly DataModelPointOptions[],
  connections: readonly DataModelConnectionOptions[],
): TreeNode[] {
  const nodes = new Map<string, { text: string; children: TreeNode[] }>(
    points
      .filter((point) => point.type === "node" || point.type === undefined)
      .map((point) => [point.modelId, { text: dataModelTextOf(point), children: [] }]),
  );
  const parents = new Map<string, string>();
  for (const connection of connections) {
    if (connection.type === "parOf" || connection.type === undefined)
      parents.set(connection.destinationId, connection.sourceId);
  }
  for (const [id, node] of nodes) {
    const parent = nodes.get(parents.get(id) ?? "");
    if (parent?.children) parent.children.push(node);
  }
  return [...nodes]
    .filter(([id]) => {
      const parent = parents.get(id);
      return !parent || !nodes.has(parent);
    })
    .map(([, node]) => node);
}

/** Text of every a:t below an element, in document order. */
function drawingTextOf(element: Element | undefined): string {
  if (!element) return "";
  return (element.elements ?? [])
    .map((child) =>
      child.name === "a:t"
        ? (child.elements ?? []).map((node) => ("text" in node ? String(node.text) : "")).join("")
        : drawingTextOf(child),
    )
    .join("");
}

interface SmartArtDrawingShape {
  x: number;
  y: number;
  width: number;
  height: number;
  text: string;
  fontSize?: number;
}

/** First explicit run size, converted from DrawingML hundredths of a point. */
function drawingFontSizeOf(element: Element | undefined): number | undefined {
  if (!element) return undefined;
  const size = element.name === "a:rPr" ? Number(element.attributes?.sz) : Number.NaN;
  if (Number.isFinite(size) && size > 0) return (size * 4) / 300;
  return element.elements?.map(drawingFontSizeOf).find((value) => value != null);
}

const EMU_PER_PX = 9525;

function childOf(element: Element | undefined, name: string): Element | undefined {
  return element?.elements?.find((child) => child.name === name);
}

/** PowerPoint's dsp:drawing cache is the authoritative rendered SmartArt when
 *  the source package carries it; ignore its empty shell. */
function drawingShapesOf(raw: SmartArtOptions["raw"]): SmartArtDrawingShape[] {
  const bytes = raw?.drawing;
  if (!(bytes instanceof Uint8Array) || bytes.length === 0) return [];
  const root = parseXml(new TextDecoder().decode(bytes));
  const shapes: SmartArtDrawingShape[] = [];
  const visit = (element: Element | undefined): void => {
    if (element?.name === "dsp:sp") {
      const xfrm = childOf(childOf(element, "dsp:spPr"), "a:xfrm");
      const off = childOf(xfrm, "a:off");
      const ext = childOf(xfrm, "a:ext");
      const text = drawingTextOf(childOf(element, "dsp:txBody")).trim();
      const x = Number(off?.attributes?.x);
      const y = Number(off?.attributes?.y);
      const width = Number(ext?.attributes?.cx);
      const height = Number(ext?.attributes?.cy);
      if (text && [x, y, width, height].every(Number.isFinite)) {
        const fontSize = drawingFontSizeOf(childOf(element, "dsp:txBody"));
        shapes.push({
          x: x / EMU_PER_PX,
          y: y / EMU_PER_PX,
          width: width / EMU_PER_PX,
          height: height / EMU_PER_PX,
          text,
          ...(fontSize == null ? {} : { fontSize }),
        });
      }
    }
    element?.elements?.forEach(visit);
  };
  visit(root);
  return shapes;
}

export function smartArtMember(
  smartArt: SmartArtOptions,
  t: Xform,
  childPath: readonly number[] | undefined,
): LayoutDrawingMember {
  const layout =
    typeof smartArt.layout === "string"
      ? smartArt.layout
      : typeof smartArt.layout?.uniqueId === "string"
        ? (smartArt.layout.uniqueId.split("/").pop() ?? undefined)
        : undefined;
  return {
    kind: "smartArt",
    x: t.sx * emuOf(smartArt.x) + t.dx,
    y: t.sy * emuOf(smartArt.y) + t.dy,
    width: t.sx * emuOf(smartArt.width),
    height: t.sy * emuOf(smartArt.height),
    ...(layout ? { layout } : {}),
    ...(childPath ? { childPath } : {}),
    // The complete data model preserves source order and nested text. The
    // public `nodes` tree remains an authoring-compatible projection, but some
    // parsed packages reverse it or flatten nested points, so it must not
    // override a present model.
    nodes: smartArt.dataModel?.points?.length
      ? dataModelNodesOf(
          dataModelPointsOf(smartArt.dataModel.points),
          smartArt.dataModel.connections ?? [],
        )
      : smartArt.nodes,
    ...(drawingShapesOf(smartArt.raw).length > 0
      ? { drawingShapes: drawingShapesOf(smartArt.raw) }
      : {}),
  };
}
