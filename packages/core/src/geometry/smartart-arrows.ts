import type { LayoutDrawingMember, LayoutSmartArtNode } from "@docen/layout";

type SmartArtMember = Extract<LayoutDrawingMember, { kind: "smartArt" }>;
type DrawingShape = NonNullable<SmartArtMember["drawingShapes"]>[number];

function squareEdge(x: number, y: number): number {
  return Math.hypot(x, y) / (2 * Math.max(Math.abs(x), Math.abs(y)));
}

export function convergingArrows(
  nodes: readonly LayoutSmartArtNode[],
  width: number,
  height: number,
  reversed: boolean,
  fill: string,
): DrawingShape[] {
  const count = nodes.length;
  if (count === 0 || width <= 0 || height <= 0) return [];
  const firstAngle = count === 2 ? (reversed ? 90 : 270) : 0;
  const turn = (reversed ? -360 : 360) / count;
  const directions = nodes.map((node, index) => {
    const rotation = firstAngle + index * turn;
    const radians = (rotation * Math.PI) / 180;
    return { node, rotation, x: Math.sin(radians), y: -Math.cos(radians) };
  });

  let radius = 0;
  if (count === 2) radius = 1.1 / 2;
  if (count > 2) {
    let spacing = -0.35;
    if (count === 5) spacing = -0.2;
    if (count === 6 || count === 7 || count >= 9) spacing = -0.1;
    if (count === 8) spacing = 0;
    const chord = 2 * Math.sin(Math.PI / count);
    let edgeDistance = 0;
    let inwardReach = 0;
    for (const [index, current] of directions.entries()) {
      const next = directions[(index + 1) % count]!;
      edgeDistance = Math.max(edgeDistance, 2 * squareEdge(next.x - current.x, next.y - current.y));
      inwardReach = Math.max(inwardReach, squareEdge(current.x, current.y));
    }
    radius = (edgeDistance + spacing) / chord;
    if (radius < inwardReach) radius = edgeDistance / chord;
  }

  const left = Math.min(...directions.map(({ x }) => x * radius - 0.5));
  const right = Math.max(...directions.map(({ x }) => x * radius + 0.5));
  const top = Math.min(...directions.map(({ y }) => y * radius - 0.5));
  const bottom = Math.max(...directions.map(({ y }) => y * radius + 0.5));
  const size = Math.min(width / (right - left), height / (bottom - top));
  return directions.map(({ node, rotation, x, y }) => ({
    x: width / 2 + (x * radius - (left + right) / 2 - 0.5) * size,
    y: height / 2 + (y * radius - (top + bottom) / 2 - 0.5) * size,
    width: size,
    height: size,
    text: node.text ?? "",
    fontSize: Math.min((65 * 4) / 3, size / 5),
    rotation,
    textRotation: -90 * Math.round(rotation / 90) || 0,
    preset: "downArrow",
    adjustmentValues: [{ name: "adj2", formula: "val 35000" }],
    fill: node.fill ?? fill,
    lineColor: null,
  }));
}
