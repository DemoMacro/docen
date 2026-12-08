import type { LayoutDrawingMember } from "@docen/layout";
import { Ellipse, Group, Path as LeaferPath, Rect, Text, type IGroup } from "leafer-ui";

import { presetShapeLayers, presetShapeTextRect } from "../geometry/preset-shape";
import { blendRgb, transformColor } from "./color-transform";
import { shadowEffectOf } from "./image";
import { familyOf, nodesOf, smartArtBoxes } from "./smartart-boxes";

type SmartArtMember = Extract<LayoutDrawingMember, { kind: "smartArt" }>;
type DrawingShape = NonNullable<SmartArtMember["drawingShapes"]>[number];
const LINK = "#8496B0";

const SHADE_BLEND = {
  darken: { color: "000000", amount: 0.4 },
  darkenLess: { color: "000000", amount: 50 / 255 },
  lighten: { color: "FFFFFF", amount: 0.4 },
  lightenLess: { color: "FFFFFF", amount: 50 / 255 },
} as const;

function paintFrontBevel(
  tree: IGroup,
  x: number,
  y: number,
  width: number,
  height: number,
  color: string,
  bevel: { width: number; depth: number },
): void {
  const inset = Math.min(bevel.width, width / 4, height / 4);
  const right = width - inset;
  const bottom = height - inset;
  const relief = Math.min(1, bevel.depth / inset);
  const tone = (lightness: number): string =>
    `#${transformColor(color, { lumMod: 100 + lightness * relief }).color}`;
  tree.add(
    new Rect({
      x,
      y,
      width,
      height,
      fill: {
        type: "linear",
        stops: [
          { offset: 0, color: tone(45) },
          { offset: 1, color: tone(-50) },
        ],
      },
    }),
  );
  const faces = [
    { path: `M 0 0 L ${width} 0 L ${right} ${inset} L ${inset} ${inset} Z`, fill: tone(110) },
    { path: `M 0 0 L ${inset} ${inset} L ${inset} ${bottom} L 0 ${height} Z`, fill: tone(160) },
    {
      path: `M ${width} 0 L ${width} ${height} L ${right} ${bottom} L ${right} ${inset} Z`,
      fill: tone(55),
    },
    {
      path: `M 0 ${height} L ${inset} ${bottom} L ${right} ${bottom} L ${width} ${height} Z`,
      fill: tone(-75),
    },
  ];
  for (const face of faces) tree.add(new LeaferPath({ x, y, ...face }));
}

function paintDrawingShape(tree: IGroup, member: SmartArtMember, shape: DrawingShape): void {
  let x = member.x + shape.x;
  let y = member.y + shape.y;
  let target = tree;
  if (shape.rotation) {
    target = new Group({
      x: x + shape.width / 2,
      y: y + shape.height / 2,
      rotation: shape.rotation,
    });
    tree.add(target);
    x = -shape.width / 2;
    y = -shape.height / 2;
  }

  const fill = shape.fill === null ? undefined : (shape.fill ?? "F3F4F6");
  const paint = typeof fill === "string" ? `#${fill}` : fill;
  const stroke = shape.lineColor === null ? undefined : `#${shape.lineColor ?? "8496B0"}`;
  const strokeWidth = shape.lineWidth ?? 1;
  const outlines =
    shape.preset && shape.preset !== "rect"
      ? presetShapeLayers(shape.preset, shape.width, shape.height, shape.adjustmentValues)
      : undefined;
  if (outlines?.length) {
    for (const outline of outlines) {
      const mode = outline.fill;
      let pathFill = mode === "none" ? undefined : paint;
      if (fill && mode !== "none" && mode !== "norm") {
        const blend = SHADE_BLEND[mode];
        if (typeof fill === "string") {
          pathFill = `#${blendRgb(fill, blend.color, blend.amount)}${fill.slice(6)}`;
        }
      }
      const pathStroke = outline.stroke ? stroke : undefined;
      if (!pathFill && !pathStroke) continue;
      target.add(
        new LeaferPath({
          x,
          y,
          path: outline.d,
          fill: pathFill,
          stroke: pathStroke,
          strokeWidth,
          ...(pathFill ? shadowEffectOf(shape.shadow) : {}),
        }),
      );
    }
  } else {
    target.add(
      new Rect({
        x,
        y,
        width: shape.width,
        height: shape.height,
        fill: paint,
        stroke,
        strokeWidth,
        ...shadowEffectOf(shape.shadow),
      }),
    );
  }
  if (!shape.text) return;

  const textRect =
    shape.preset && shape.textRotation !== undefined
      ? presetShapeTextRect(shape.preset, shape.width, shape.height, shape.adjustmentValues)
      : undefined;
  const textWidth = textRect ? textRect.r - textRect.l : shape.width;
  const textHeight = textRect ? textRect.b - textRect.t : shape.height;
  x += (textRect?.l ?? 0) + textWidth / 2;
  y += (textRect?.t ?? 0) + textHeight / 2;
  const sideways = Math.abs((shape.textRotation ?? 0) % 180) === 90;
  const width = Math.max(12, (sideways ? textHeight : textWidth) - 12);
  const height = Math.max(14, (sideways ? textWidth : textHeight) - 8);
  if (shape.textRotation) {
    const textGroup = new Group({ x, y, rotation: shape.textRotation });
    target.add(textGroup);
    target = textGroup;
    x = 0;
    y = 0;
  }
  target.add(
    new Text({
      x: x - width / 2,
      y: y - height / 2,
      width,
      height,
      text: shape.text,
      fontSize: shape.fontSize ?? 12,
      fill: shape.textColor ? `#${shape.textColor}` : "#FFFFFF",
      textAlign: shape.textAlign ?? "center",
      verticalAlign: "middle",
      overflow: "ellipsis",
    }),
  );
}

export function paintSmartArt(tree: IGroup, member: SmartArtMember): void {
  if (member.drawingShapes?.length) {
    for (const shape of member.drawingShapes) paintDrawingShape(tree, member, shape);
    return;
  }
  const nodes = nodesOf(member.nodes);
  const family = familyOf(member.layout);
  const { boxes, links } = smartArtBoxes(member);

  if (nodes.length === 0) {
    tree.add(
      new Rect({
        x: member.x,
        y: member.y,
        width: member.width,
        height: member.height,
        fill: "#F3F4F6",
        stroke: LINK,
        strokeWidth: 1,
        cornerRadius: 6,
      }),
    );
    return;
  }

  if (family === "cycle") {
    tree.add(
      new Ellipse({
        x: member.x + member.width * 0.12,
        y: member.y + member.height * 0.18,
        width: member.width * 0.76,
        height: member.height * 0.64,
        fill: "transparent",
        stroke: LINK,
        strokeWidth: 1.5,
      }),
    );
  }

  for (const link of links) {
    const bendY = link.bendY ?? (link.y1 + link.y2) / 2;
    tree.add(
      new LeaferPath({
        x: member.x,
        y: member.y,
        path: `M ${link.x1} ${link.y1} L ${link.x1} ${bendY} L ${link.x2} ${bendY} L ${link.x2} ${link.y2}`,
        stroke: LINK,
        strokeWidth: 1.5,
      }),
    );
  }

  for (const [index, box] of boxes.entries()) {
    const x = member.x + box.x;
    const y = member.y + box.y;
    if (box.bevel) {
      paintFrontBevel(tree, x, y, box.width, box.height, box.fill, box.bevel);
    } else {
      tree.add(
        new Rect({
          x,
          y,
          width: box.width,
          height: box.height,
          fill: `#${box.fill}`,
          stroke: "#FFFFFF",
          strokeWidth: 1,
          cornerRadius: 6,
        }),
      );
    }
    tree.add(
      new Text({
        x: x + 6,
        y: y + 4,
        width: Math.max(12, box.width - 12),
        height: Math.max(14, box.height - 8),
        text: box.text,
        fontSize: box.fontSize ?? Math.max(10, Math.min(15, box.width / 8, box.height / 3)),
        fill: "#FFFFFF",
        textAlign: "center",
        verticalAlign: "middle",
        overflow: "ellipsis",
      }),
    );
    if (family === "process" && index < boxes.length - 1) {
      const current = boxes[index]!;
      const next = boxes[index + 1]!;
      const y = member.y + current.y + current.height / 2;
      const x0 = member.x + current.x + current.width;
      const x1 = member.x + next.x;
      tree.add(
        new LeaferPath({
          path: `M ${x0 + 2} ${y} L ${x1 - 8} ${y} M ${x1 - 8} ${y} L ${x1 - 14} ${y - 5} M ${x1 - 8} ${y} L ${x1 - 14} ${y + 5}`,
          stroke: LINK,
          strokeWidth: 1.5,
        }),
      );
    }
  }
}
