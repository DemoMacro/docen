import {
  EMU_PER_PX,
  emuToPx,
  type LayoutDrawingMember,
  type LayoutSmartArtNode,
} from "@docen/layout";
import type { ReadContext } from "@office-open/core";
import {
  parseColorChoiceElement,
  presetGeometryDesc,
  type ColorListOptions,
  type Scene3DOptions,
  type Shape3DOptions,
  type SolidFillOptions,
} from "@office-open/core/drawing";
import type {
  ColorDefinitionOptions,
  DataModelConnectionOptions,
  DataModelOptions,
  DataModelPointMemberOptions,
  DataModelPointOptions,
  LayoutDefinitionOptions,
  PointPropertySetOptions,
  SmartArtRawParts,
  StyleDefinitionOptions,
  StyleLabelOptions,
  TreeNode,
} from "@office-open/core/smartart";
import type { FormatSchemeOptions } from "@office-open/core/theme";
import { parse as parseXml, XmlParseError, type Element } from "@office-open/xml";

import { interpolateHsl, transformColor } from "../paint/color-transform";
import { measureEmu } from "./drawing-props";
import { convergingArrows } from "./smartart-arrows";
import { equationShapes, type EquationStyle } from "./smartart-equation";
import { verticalListShapes, type ListItemStyle } from "./smartart-list";
import { basicRadial } from "./smartart-radial";
import { schemeTokenOf, type ThemeColors } from "./theme-colors";

export interface SmartArtData {
  nodes: readonly TreeNode[];
  dataModel?: DataModelOptions;
  layout?: string | LayoutDefinitionOptions;
  style?: string | StyleDefinitionOptions;
  color?: string | ColorDefinitionOptions;
  raw?: SmartArtRawParts;
}

type SmartArtMember = Extract<LayoutDrawingMember, { kind: "smartArt" }>;
type SmartArtFrame = Pick<SmartArtMember, "x" | "y" | "width" | "height" | "childPath">;
type SmartArtScale = { sx: number; sy: number };

function isDataModelPoint(value: DataModelPointMemberOptions): value is DataModelPointOptions {
  return !("choices" in value);
}

function dataModelTextOf(point: DataModelPointOptions): string {
  const body = point.textBody;
  if (!body?.paragraphs) return body?.text ?? point.text ?? "";
  return body.paragraphs
    .map((paragraph) => {
      if (typeof paragraph === "string") return paragraph;
      if (paragraph.text !== undefined) return paragraph.text;
      return (paragraph.children ?? [])
        .map((run) => {
          if (typeof run === "string") return run;
          if ("break" in run) return "\n";
          return "text" in run ? (run.text ?? "") : "";
        })
        .join("");
    })
    .join("\n");
}

const DEFAULT_THEME_COLORS: ThemeColors = {
  dark1: "000000",
  light1: "FFFFFF",
  dark2: "44546A",
  light2: "E7E6E6",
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
  if (value === undefined || (typeof value === "object" && !("value" in value))) return undefined;
  const token = (typeof value === "string" ? value : value.value).replace(/^#/, "");
  if (/^[0-9A-F]{6}$/i.test(token)) return token.toUpperCase();
  return (
    schemeTokenOf(token, themeColors, schemeTokenOf(token, DEFAULT_THEME_COLORS, "")) || undefined
  );
}

function fillColorOf(
  point: DataModelPointOptions,
  associated: PointPropertySetOptions | undefined,
  label: string,
  style: StyleLabelOptions | undefined,
  smartArt: SmartArtData,
  themeColors?: ThemeColors,
): string | undefined {
  const shapeFill = point.shapeProperties?.fill;
  if (shapeFill && typeof shapeFill === "object" && shapeFill.type === "solid") {
    const color = colorValueOf(shapeFill.color, themeColors);
    if (color) return color;
  }
  const colorDefinition =
    typeof smartArt.color === "object"
      ? (smartArt.color.styleLabels?.find((item) => item.name === label) ??
        smartArt.color.styleLabels?.[0])
      : undefined;
  const index = point.propertySet?.presentationStyleIndex ?? associated?.presentationStyleIndex;
  const count = point.propertySet?.presentationStyleCount ?? associated?.presentationStyleCount;
  const color = listColorOf(colorDefinition?.fillColorList, index, count, themeColors);
  return color ?? colorValueOf(style?.style?.fillReference?.color, themeColors);
}

function listColorOf(
  list: ColorListOptions | undefined,
  index = 0,
  count = 1,
  themeColors?: ThemeColors,
): string | undefined {
  if (!list?.colors?.length) return undefined;
  const { colors } = list;
  const resolve = (value: SolidFillOptions | undefined): string | undefined => {
    const base = colorValueOf(value, themeColors);
    return base && transformColor(base, value?.transforms).color;
  };
  const position = Math.max(0, index);
  if (list.meth === "repeat" || count <= 1) return resolve(colors[position % colors.length]);
  const progress = Math.min(1, position / (count - 1));
  const fraction = list.meth === "cycle" ? 1 - Math.abs(1 - 2 * progress) : progress;
  const offset = fraction * (colors.length - 1);
  const start = Math.floor(offset);
  const from = resolve(colors[start]);
  const to = resolve(colors[start + 1]);
  return from && to ? interpolateHsl(from, to, offset - start) : (from ?? to);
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

function frontBevelOf(
  shape: Shape3DOptions | undefined,
  scene: Scene3DOptions | undefined,
  scale: SmartArtScale,
): LayoutSmartArtNode["bevel"] {
  if (!shape) return undefined;
  const bevel = shape.bevelT;
  if (
    bevel?.prst !== "relaxedInset" ||
    shape.prstMaterial !== "plastic" ||
    shape.extrusionH ||
    shape.contourW ||
    scene?.camera.preset !== "orthographicFront" ||
    scene.lightRig.rig !== "threePt" ||
    scene.lightRig.direction !== "top"
  )
    return undefined;
  const rotation = scene.camera.rotation;
  if (rotation?.lat || rotation?.lon || rotation?.rev) return undefined;
  const width = emuToPx(measureEmu(bevel.w ?? 76200) ?? 0) * Math.abs(scale.sx);
  const depth = emuToPx(measureEmu(bevel.h ?? 76200) ?? 0) * Math.abs(scale.sy);
  return width > 0 && depth > 0 ? { width, depth } : undefined;
}

/** Derive the painter's editable tree when only the complete 0.15 data model
 *  is present (the common parsed form; authoring may supply nodes directly). */
function dataModelNodesOf(
  points: readonly DataModelPointOptions[],
  connections: readonly DataModelConnectionOptions[],
  smartArt: SmartArtData,
  scale: SmartArtScale,
  themeColors?: ThemeColors,
): [string, LayoutSmartArtNode][] {
  const presentation = new Map<string, DataModelPointOptions>();
  const presentationBranches = new Map<string, LayoutSmartArtNode["branch"]>();
  for (const point of points) {
    const properties = point.propertySet;
    if (!properties) continue;
    const id = properties.presentationAssociationId;
    if (point.type !== "pres" || id === undefined) continue;
    if (properties.presentationStyleLabel && !presentation.has(id)) presentation.set(id, point);
    const branch = properties.presentationLayoutVariables?.hierBranch?.val;
    if (branch) presentationBranches.set(id, branch);
  }
  const definition = typeof smartArt.style === "object" ? smartArt.style : undefined;
  const nodes = new Map<string, LayoutSmartArtNode & { children: LayoutSmartArtNode[] }>(
    points
      .filter((point) => point.type === undefined || point.type === "node" || point.type === "asst")
      .map((point) => {
        const associated = presentation.get(point.modelId);
        const defaultLabel = point.type === "asst" ? "asst0" : "node0";
        const label =
          point.propertySet?.presentationStyleLabel ??
          associated?.propertySet?.presentationStyleLabel ??
          defaultLabel;
        const style = definition?.styleLabels?.find((item) => item.name === label);
        const fill = fillColorOf(
          point,
          associated?.propertySet,
          label,
          style ?? definition?.styleLabels?.[0],
          smartArt,
          themeColors,
        );
        const shape =
          point.shapeProperties?.shape3d ?? associated?.shapeProperties?.shape3d ?? style?.shape3d;
        const scene =
          point.shapeProperties?.scene3d ??
          associated?.shapeProperties?.scene3d ??
          style?.scene3d ??
          definition?.scene3d;
        const bevel = frontBevelOf(shape, scene, scale);
        const branch = point.propertySet?.presentationLayoutVariables?.hierBranch?.val;
        const layoutBranch = branch ?? presentationBranches.get(point.modelId);
        return [
          point.modelId,
          {
            text: dataModelTextOf(point),
            children: [],
            ...(fill ? { fill } : {}),
            ...(bevel ? { bevel } : {}),
            ...(point.type === "asst" ? { role: "assistant" } : {}),
            ...(layoutBranch ? { branch: layoutBranch } : {}),
          },
        ];
      }),
  );
  const parents = new Map<string, DataModelConnectionOptions>();
  for (const connection of connections) {
    if (connection.type === "parOf" || connection.type === undefined)
      parents.set(connection.destinationId, connection);
  }
  const orderOf = (id: string) => parents.get(id)?.sourceOrder ?? Number.MAX_SAFE_INTEGER;
  const ordered = [...nodes].sort(([left], [right]) => orderOf(left) - orderOf(right));
  const roots: [string, LayoutSmartArtNode][] = [];
  for (const [id, node] of ordered) {
    const connection = parents.get(id);
    const parent = connection ? nodes.get(connection.sourceId) : undefined;
    if (parent) parent.children.push(node);
    else roots.push([id, node]);
  }
  return roots;
}

function equationStylesOf(
  roots: readonly [string, LayoutSmartArtNode][],
  points: readonly DataModelPointOptions[],
  connections: readonly DataModelConnectionOptions[],
  smartArt: SmartArtData,
  themeColors?: ThemeColors,
): EquationStyle[] {
  const presentations = new Map<string, PointPropertySetOptions>();
  const modelPoints = new Map<string, DataModelPointOptions>();
  for (const point of points) {
    modelPoints.set(point.modelId, point);
    const properties = point.propertySet;
    const id = properties?.presentationAssociationId;
    if (
      point.type === "pres" &&
      id !== undefined &&
      properties?.presentationStyleLabel &&
      !presentations.has(id)
    ) {
      presentations.set(id, properties);
    }
  }
  const transitions = new Map<string, string>();
  for (const connection of connections) {
    if (
      (connection.type === "parOf" || connection.type === undefined) &&
      connection.siblingTransitionId
    ) {
      transitions.set(connection.destinationId, connection.siblingTransitionId);
    }
  }
  const styles = typeof smartArt.style === "object" ? smartArt.style.styleLabels : undefined;
  const colors = typeof smartArt.color === "object" ? smartArt.color.styleLabels : undefined;
  return roots.map(([id]) => {
    const properties = modelPoints.get(id)?.propertySet;
    const presented = presentations.get(id);
    const label =
      properties?.presentationStyleLabel ?? presented?.presentationStyleLabel ?? "node0";
    const style = styles?.find((item) => item.name === label);
    const color = colors?.find((item) => item.name === label);
    const textColor =
      listColorOf(
        color?.textFillColorList,
        properties?.presentationStyleIndex ?? presented?.presentationStyleIndex,
        properties?.presentationStyleCount ?? presented?.presentationStyleCount,
        themeColors,
      ) ?? colorValueOf(style?.style?.fontReference?.color, themeColors);
    const transitionId = transitions.get(id);
    const transition = transitionId === undefined ? undefined : modelPoints.get(transitionId);
    if (!transition) return { textColor, operandStyle: style?.style };
    const transitionProps = presentations.get(transition.modelId);
    const transitionLabel =
      transition.propertySet?.presentationStyleLabel ?? transitionProps?.presentationStyleLabel;
    if (!transitionLabel) return { textColor, operandStyle: style?.style };
    const transitionStyle = styles?.find((item) => item.name === transitionLabel);
    return {
      textColor,
      operandStyle: style?.style,
      operatorStyle: transitionStyle?.style,
      operatorFill: fillColorOf(
        transition,
        transitionProps,
        transitionLabel,
        transitionStyle,
        smartArt,
        themeColors,
      ),
    };
  });
}

function verticalListStylesOf(
  roots: readonly [string, LayoutSmartArtNode][],
  points: readonly DataModelPointOptions[],
  smartArt: SmartArtData,
  themeColors?: ThemeColors,
): ListItemStyle[] {
  const details = new Map<string, DataModelPointOptions>();
  for (const point of points) {
    const properties = point.propertySet;
    const id = properties?.presentationAssociationId;
    if (
      id !== undefined &&
      point.type === "pres" &&
      properties?.presentationName === "descendantText"
    ) {
      details.set(id, point);
    }
  }
  const styles = typeof smartArt.style === "object" ? smartArt.style.styleLabels : undefined;
  const colors = typeof smartArt.color === "object" ? smartArt.color.styleLabels : undefined;
  return roots.map(([id]) => {
    const point = details.get(id);
    if (!point) return {};
    const properties = point.propertySet;
    const label = properties?.presentationStyleLabel ?? "alignAccFollowNode1";
    const style = styles?.find((item) => item.name === label);
    const color = colors?.find((item) => item.name === label);
    const geometry = point.shapeProperties?.geometry;
    return {
      fill: fillColorOf(point, undefined, label, style, smartArt, themeColors),
      textColor:
        listColorOf(
          color?.textFillColorList,
          properties?.presentationStyleIndex,
          properties?.presentationStyleCount,
          themeColors,
        ) ?? colorValueOf(style?.style?.fontReference?.color, themeColors),
      preset: typeof geometry === "string" ? geometry : geometry?.preset,
      adjustmentValues: typeof geometry === "object" ? geometry?.adjustmentValues : undefined,
      bullets: properties?.presentationLayoutVariables?.bulletEnabled?.val,
    };
  });
}

function layoutNodesOf(nodes: readonly TreeNode[]): LayoutSmartArtNode[] {
  return nodes.map((node) => ({
    text: node.text,
    children: layoutNodesOf(node.children ?? []),
  }));
}

function drawingTextOf(body: Element | undefined): string {
  const paragraphs = body?.elements?.filter((paragraph) => paragraph.name === "a:p") ?? [];
  return paragraphs
    .map((paragraph) =>
      (paragraph.elements ?? [])
        .map((child) => {
          if (child.name === "a:br") return "\n";
          if (child.name !== "a:r" && child.name !== "a:fld") return "";
          const text = childOf(child, "a:t");
          return (text?.elements ?? [])
            .map((node) => ("text" in node ? String(node.text) : ""))
            .join("");
        })
        .join(""),
    )
    .join("\n");
}

type SmartArtDrawingShape = NonNullable<SmartArtMember["drawingShapes"]>[number];

const DRAWING_READ_CONTEXT: ReadContext = {
  resolveRelationship: () => undefined,
  getPart: () => undefined,
  getRaw: () => undefined,
};

/** First explicit run size, converted from DrawingML hundredths of a point. */
function drawingFontSizeOf(element: Element | undefined): number | undefined {
  if (!element) return undefined;
  const size = element.name === "a:rPr" ? Number(element.attributes?.sz) : Number.NaN;
  if (Number.isFinite(size) && size > 0) return (size * 4) / 300;
  return element.elements?.map(drawingFontSizeOf).find((value) => value != null);
}

function childOf(element: Element | undefined, name: string): Element | undefined {
  return element?.elements?.find((child) => child.name === name);
}

function drawingColorOf(
  element: Element | undefined,
  themeColors?: ThemeColors,
): string | undefined {
  for (const child of element?.elements ?? []) {
    const color = parseColorChoiceElement(child, DRAWING_READ_CONTEXT);
    if (!color) continue;
    const base =
      colorValueOf(color, themeColors) ?? ("lastClr" in color ? color.lastClr : undefined);
    if (!base) return undefined;
    const resolved = transformColor(base, color.transforms);
    if (resolved.alpha === 1) return resolved.color;
    const alpha = Math.round(resolved.alpha * 255)
      .toString(16)
      .padStart(2, "0");
    return `${resolved.color}${alpha}`;
  }
  return undefined;
}

function drawingFillOf(
  element: Element | undefined,
  themeColors?: ThemeColors,
): string | null | undefined {
  if (childOf(element, "a:noFill")) return null;
  return drawingColorOf(childOf(element, "a:solidFill"), themeColors);
}

const DRAWING_NAMESPACES = {
  "http://schemas.microsoft.com/office/drawing/2008/diagram": "dsp",
  "http://schemas.openxmlformats.org/drawingml/2006/main": "a",
  "http://purl.oclc.org/ooxml/drawingml/main": "a",
} as const;

function drawingShapesOf(
  raw: SmartArtData["raw"],
  themeColors?: ThemeColors,
  scale: SmartArtScale = { sx: 1, sy: 1 },
): SmartArtDrawingShape[] {
  const bytes = raw?.drawing;
  if (!(bytes instanceof Uint8Array) || bytes.length === 0) return [];
  let root: Element;
  try {
    root = parseXml(new TextDecoder().decode(bytes), { normalizeNamespaces: DRAWING_NAMESPACES });
  } catch (error) {
    if (error instanceof XmlParseError) return [];
    throw error;
  }
  const shapes: SmartArtDrawingShape[] = [];
  const visit = (element: Element | undefined): void => {
    if (element?.name === "dsp:sp") {
      const shapeProperties = childOf(element, "dsp:spPr");
      const xfrm = childOf(shapeProperties, "a:xfrm");
      const off = childOf(xfrm, "a:off");
      const ext = childOf(xfrm, "a:ext");
      const x = Number(off?.attributes?.x);
      const y = Number(off?.attributes?.y);
      const width = Number(ext?.attributes?.cx);
      const height = Number(ext?.attributes?.cy);
      if ([x, y, width, height].every(Number.isFinite) && width > 0 && height > 0) {
        const textBody = childOf(element, "dsp:txBody");
        const fontSize = drawingFontSizeOf(textBody);
        const line = childOf(shapeProperties, "a:ln");
        const runProperties = childOf(textBody, "a:p")
          ?.elements?.flatMap((paragraph) => paragraph.elements ?? [])
          .find((child) => child.name === "a:rPr");
        const fill = drawingFillOf(shapeProperties, themeColors);
        const lineColor = drawingFillOf(line, themeColors);
        const textColor =
          drawingFillOf(runProperties, themeColors) ??
          drawingColorOf(childOf(childOf(element, "dsp:style"), "a:fontRef"), themeColors);
        const presetGeometry = childOf(shapeProperties, "a:prstGeom");
        const geometry =
          presetGeometry && presetGeometryDesc.parse(presetGeometry, DRAWING_READ_CONTEXT);
        const rotation = Number(xfrm?.attributes?.rot ?? 0) / 60000;
        shapes.push({
          x: (x * scale.sx) / EMU_PER_PX,
          y: (y * scale.sy) / EMU_PER_PX,
          width: (width * scale.sx) / EMU_PER_PX,
          height: (height * scale.sy) / EMU_PER_PX,
          text: drawingTextOf(textBody),
          ...(fill === undefined ? {} : { fill }),
          ...(textColor ? { textColor } : {}),
          ...(lineColor === undefined ? {} : { lineColor }),
          ...(line?.attributes?.w == null
            ? {}
            : { lineWidth: Number(line.attributes.w) / EMU_PER_PX }),
          ...(geometry?.preset ? { preset: geometry.preset } : {}),
          ...(geometry?.adjustmentValues ? { adjustmentValues: geometry.adjustmentValues } : {}),
          ...(rotation ? { rotation } : {}),
          ...(fontSize == null ? {} : { fontSize }),
        });
      }
    }
    element?.elements?.forEach(visit);
  };
  visit(root);
  return shapes;
}

export function projectSmartArt(
  smartArt: SmartArtData,
  frame: SmartArtFrame,
  themeColors?: ThemeColors,
  scale: SmartArtScale = { sx: 1, sy: 1 },
  formatScheme?: FormatSchemeOptions,
): SmartArtMember {
  const layoutId =
    typeof smartArt.layout === "string" ? smartArt.layout : smartArt.layout?.uniqueId;
  const layout = layoutId?.split("#")[0]?.split("/").at(-1);
  const points = dataModelPointsOf(smartArt.dataModel?.points ?? []);
  const connections = smartArt.dataModel?.connections ?? [];
  const roots = dataModelNodesOf(points, connections, smartArt, scale, themeColors);
  const nodes = points.length ? roots.map(([, node]) => node) : layoutNodesOf(smartArt.nodes);
  let drawingShapes = drawingShapesOf(smartArt.raw, themeColors, scale);
  if (drawingShapes.length === 0) {
    const documentPoint = points.find((point) => point.type === "doc");
    const presentationPoint =
      documentPoint &&
      points.find(
        (point) =>
          point.type === "pres" &&
          point.propertySet?.presentationAssociationId === documentPoint.modelId,
      );
    const direction =
      documentPoint?.propertySet?.presentationLayoutVariables?.direction?.val ??
      presentationPoint?.propertySet?.presentationLayoutVariables?.direction?.val;
    const reversed = direction === "reversed";
    const fill = schemeTokenOf("accent1", themeColors, "4472C4");
    const { width, height } = frame;
    switch (layout) {
      case "arrow5":
        drawingShapes = convergingArrows(nodes, width, height, reversed, fill);
        break;
      case "radial5":
        drawingShapes = basicRadial(nodes, width, height, reversed, fill);
        break;
      case "equation1": {
        const styles = equationStylesOf(roots, points, connections, smartArt, themeColors);
        drawingShapes = equationShapes(
          nodes,
          width,
          height,
          reversed,
          fill,
          styles,
          formatScheme,
          themeColors,
        );
        break;
      }
      case "vList5": {
        const styles = verticalListStylesOf(roots, points, smartArt, themeColors);
        drawingShapes = verticalListShapes(nodes, width, height, reversed, fill, styles);
        break;
      }
    }
  }
  return {
    kind: "smartArt",
    ...frame,
    ...(layout ? { layout } : {}),
    nodes,
    ...(drawingShapes.length > 0 ? { drawingShapes } : {}),
  };
}
