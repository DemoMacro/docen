// Graphic-frame SmartArt (p:graphicFrame dgm:relIds) projection: the frame
// plus the parsed node tree and layout family. The full DGM layout engine is
// a later batch; the painter consumes this normalized fallback payload.

import type { LayoutDrawingMember, LayoutSmartArtNode } from "@docen/layout";
import type { UniversalMeasure } from "@office-open/core";
import type { SolidFillOptions } from "@office-open/core/drawing";
import type {
  ColorDefinitionOptions,
  DataModelConnectionOptions,
  DataModelOptions,
  DataModelPointMemberOptions,
  DataModelPointOptions,
  LayoutDefinitionOptions,
  SmartArtRawParts,
  StyleDefinitionOptions,
  TreeNode,
} from "@office-open/core/smartart";
import { parse as parseXml } from "@office-open/xml";
import type { Element } from "@office-open/xml";

import { emuOf, type Xform } from "./geometry";
import type { ThemeColors } from "./table-style";

/** The format-neutral SmartArt fields needed by the renderer. Spreadsheet
 * drawing frames use cell anchors instead of an OOXML transform, but their
 * canonical payload has the same data model and definition parts. */
export interface SmartArtProjectionOptions {
  x?: number | UniversalMeasure;
  y?: number | UniversalMeasure;
  width?: number | UniversalMeasure;
  height?: number | UniversalMeasure;
  nodes: readonly TreeNode[];
  dataModel?: DataModelOptions;
  layout?: string | LayoutDefinitionOptions;
  style?: string | StyleDefinitionOptions;
  color?: string | ColorDefinitionOptions;
  raw?: SmartArtRawParts;
}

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

const DEFAULT_THEME_COLORS: Record<string, string> = {
  dk1: "000000",
  lt1: "FFFFFF",
  dk2: "1F1F1F",
  lt2: "E7E6E6",
  tx1: "000000",
  bg1: "FFFFFF",
  tx2: "44546A",
  bg2: "E7E6E6",
  accent1: "4472C4",
  accent2: "ED7D31",
  accent3: "A5A5A5",
  accent4: "FFC000",
  accent5: "5B9BD5",
  accent6: "70AD47",
};

function colorValueOf(
  value: string | SolidFillOptions | undefined,
  themeColors?: ThemeColors,
): string | undefined {
  if (value === undefined) return undefined;
  const token =
    typeof value === "string"
      ? value.replace(/^#/, "").toUpperCase()
      : "value" in value
        ? String(value.value).replace(/^#/, "").toUpperCase()
        : "";
  if (!token) return undefined;
  return /^[0-9A-F]{6}$/.test(token)
    ? token
    : (themeColors?.[token as keyof ThemeColors] ?? DEFAULT_THEME_COLORS[token]);
}

function fillColorOf(
  point: DataModelPointOptions,
  smartArt: SmartArtProjectionOptions,
  themeColors?: ThemeColors,
): string | undefined {
  const shapeFill = point.shapeProperties?.fill;
  if (shapeFill && typeof shapeFill === "object" && shapeFill.type === "solid") {
    const color = colorValueOf(shapeFill.color, themeColors);
    if (color) return color;
  }
  const label = point.propertySet?.presentationStyleLabel ?? "node0";
  const colorDefinition =
    typeof smartArt.color === "object"
      ? (smartArt.color.styleLabels?.find((item) => item.name === label) ??
        smartArt.color.styleLabels?.[0])
      : undefined;
  const color = colorValueOf(colorDefinition?.fillColorList?.colors?.[0], themeColors);
  if (color) return color;
  const styleDefinition =
    typeof smartArt.style === "object"
      ? (smartArt.style.styleLabels?.find((item) => item.name === label) ??
        smartArt.style.styleLabels?.[0])
      : undefined;
  return colorValueOf(styleDefinition?.style?.fillReference?.color, themeColors);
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
  smartArt: SmartArtProjectionOptions,
  themeColors?: ThemeColors,
): LayoutSmartArtNode[] {
  const nodes = new Map<string, { text: string; children: LayoutSmartArtNode[]; fill?: string }>(
    points
      .filter((point) => point.type === "node" || point.type === undefined)
      .map((point) => {
        const fill = fillColorOf(point, smartArt, themeColors);
        return [
          point.modelId,
          { text: dataModelTextOf(point), children: [], ...(fill ? { fill } : {}) },
        ];
      }),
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

function layoutNodesOf(nodes: readonly TreeNode[]): LayoutSmartArtNode[] {
  return nodes.map((node) => ({
    text: node.text,
    children: layoutNodesOf(node.children ?? []),
  }));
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
  fill?: string;
  textColor?: string;
  lineColor?: string;
  lineWidth?: number;
  preset?: string;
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

function drawingColorOf(
  element: Element | undefined,
  themeColors?: ThemeColors,
): string | undefined {
  const color = element?.elements?.find(
    (child) => child.name === "a:srgbClr" || child.name === "a:schemeClr",
  );
  if (!color) return undefined;
  const value = color.attributes?.val;
  return typeof value === "string" ? colorValueOf(value, themeColors) : undefined;
}

function drawingFillOf(
  element: Element | undefined,
  themeColors?: ThemeColors,
): string | undefined {
  return drawingColorOf(childOf(element, "a:solidFill"), themeColors);
}

/** PowerPoint's dsp:drawing cache is the authoritative rendered SmartArt when
 *  the source package carries it; ignore its empty shell. */
function drawingShapesOf(
  raw: SmartArtProjectionOptions["raw"],
  themeColors?: ThemeColors,
): SmartArtDrawingShape[] {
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
      if ([x, y, width, height].every(Number.isFinite) && width > 0 && height > 0) {
        const fontSize = drawingFontSizeOf(childOf(element, "dsp:txBody"));
        const shapeProperties = childOf(element, "dsp:spPr");
        const line = childOf(shapeProperties, "a:ln");
        const runProperties = childOf(childOf(element, "dsp:txBody"), "a:p")
          ?.elements?.flatMap((paragraph) => paragraph.elements ?? [])
          .find((child) => child.name === "a:rPr");
        shapes.push({
          x: x / EMU_PER_PX,
          y: y / EMU_PER_PX,
          width: width / EMU_PER_PX,
          height: height / EMU_PER_PX,
          text,
          ...(drawingFillOf(shapeProperties, themeColors)
            ? { fill: drawingFillOf(shapeProperties, themeColors) }
            : {}),
          ...(drawingColorOf(childOf(runProperties, "a:solidFill"), themeColors)
            ? { textColor: drawingColorOf(childOf(runProperties, "a:solidFill"), themeColors) }
            : {}),
          ...(drawingColorOf(childOf(line, "a:solidFill"), themeColors)
            ? {
                lineColor: drawingColorOf(childOf(line, "a:solidFill"), themeColors),
                lineWidth: Number(line?.attributes?.w ?? EMU_PER_PX) / EMU_PER_PX,
              }
            : {}),
          ...(childOf(shapeProperties, "a:prstGeom")?.attributes?.prst
            ? { preset: String(childOf(shapeProperties, "a:prstGeom")?.attributes?.prst) }
            : {}),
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
  smartArt: SmartArtProjectionOptions,
  t: Xform,
  childPath: readonly number[] | undefined,
  themeColors?: ThemeColors,
): Extract<LayoutDrawingMember, { kind: "smartArt" }> {
  const layout =
    typeof smartArt.layout === "string"
      ? smartArt.layout
      : typeof smartArt.layout?.uniqueId === "string"
        ? (smartArt.layout.uniqueId.split("/").pop() ?? undefined)
        : undefined;
  const drawingShapes = drawingShapesOf(smartArt.raw, themeColors);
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
          smartArt,
          themeColors,
        )
      : layoutNodesOf(smartArt.nodes),
    ...(drawingShapes.length > 0 ? { drawingShapes } : {}),
  };
}
