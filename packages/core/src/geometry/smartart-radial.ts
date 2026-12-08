import type { LayoutDrawingMember, LayoutSmartArtNode } from "@docen/layout";

type SmartArtMember = Extract<LayoutDrawingMember, { kind: "smartArt" }>;
type DrawingShape = NonNullable<SmartArtMember["drawingShapes"]>[number];

export function basicRadial(
  nodes: readonly LayoutSmartArtNode[],
  width: number,
  height: number,
  reversed: boolean,
  fill: string,
): DrawingShape[] {
  const center = nodes[0];
  if (!center || width <= 0 || height <= 0) return [];
  const satellites = [...(center.children ?? []), ...nodes.slice(1)];
  const count = satellites.length;
  const nodeDiameter = 1.25 * Math.max(0.5, 1 - Math.max(0, Math.ceil(count / 2) - 3) * 0.1);
  const centerRadius = 0.5;
  const nodeRadius = nodeDiameter / 2;
  const space = 0.4;
  const orbit = Math.max(
    centerRadius + space + nodeRadius,
    count > 1 ? (nodeDiameter * 1.3) / (2 * Math.sin(Math.PI / count)) : 0,
  );
  const directions = satellites.map((node, index) => {
    const rotation = ((reversed ? -360 : 360) * index) / count;
    const radians = (rotation * Math.PI) / 180;
    return { node, rotation, x: Math.sin(radians), y: -Math.cos(radians) };
  });
  let left = -centerRadius;
  let right = centerRadius;
  let top = -centerRadius;
  let bottom = centerRadius;
  for (const { x, y } of directions) {
    left = Math.min(left, x * orbit - nodeRadius);
    right = Math.max(right, x * orbit + nodeRadius);
    top = Math.min(top, y * orbit - nodeRadius);
    bottom = Math.max(bottom, y * orbit + nodeRadius);
  }
  const scale = Math.min(width / (right - left), height / (bottom - top));
  const centerX = (width - (right + left) * scale) / 2;
  const centerY = (height - (bottom + top) * scale) / 2;
  const circle = (
    node: LayoutSmartArtNode,
    x: number,
    y: number,
    radius: number,
  ): DrawingShape => ({
    x: centerX + (x - radius) * scale,
    y: centerY + (y - radius) * scale,
    width: radius * 2 * scale,
    height: radius * 2 * scale,
    text: node.text ?? "",
    fontSize: Math.min((65 * 4) / 3, radius * scale * 0.5),
    fill: node.fill ?? fill,
    preset: "ellipse",
    lineColor: null,
  });
  const arrowRadius = space / 2;
  const arrowOrbit = (centerRadius + orbit - nodeRadius) / 2;
  const arrows: DrawingShape[] = directions.map(({ node, x, y, rotation }) => ({
    x: centerX + (x * arrowOrbit - arrowRadius) * scale,
    y: centerY + (y * arrowOrbit - arrowRadius * 0.85) * scale,
    width: space * scale,
    height: space * 0.85 * scale,
    text: "",
    fill: node.fill ?? fill,
    preset: "rightArrow",
    rotation: rotation - 90,
    lineColor: null,
  }));
  return [
    ...arrows,
    circle(center, 0, 0, centerRadius),
    ...directions.map(({ node, x, y }) => circle(node, x * orbit, y * orbit, nodeRadius)),
  ];
}
