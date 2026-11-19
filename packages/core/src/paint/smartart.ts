import type { LayoutDrawingMember } from "@docen/layout";
import { Ellipse, Path as LeaferPath, Rect, Text, type IGroup } from "leafer-ui";

import { familyOf, nodesOf, smartArtBoxes } from "./smartart-boxes";

type SmartArtMember = Extract<LayoutDrawingMember, { kind: "smartArt" }>;
const LINK = "#8496B0";

export function paintSmartArt(tree: IGroup, member: SmartArtMember): void {
  if (member.drawingShapes && member.drawingShapes.length > 0) {
    for (const shape of member.drawingShapes) {
      const fill = shape.fill ? `#${shape.fill}` : "#F3F4F6";
      const stroke = shape.lineColor ? `#${shape.lineColor}` : "#8496B0";
      const common = {
        x: member.x + shape.x,
        y: member.y + shape.y,
        width: shape.width,
        height: shape.height,
        fill,
        stroke,
        strokeWidth: shape.lineWidth ?? 1,
      };
      if (shape.preset === "ellipse") tree.add(new Ellipse(common));
      else tree.add(new Rect({ ...common, cornerRadius: shape.preset === "roundRect" ? 6 : 0 }));
      if (shape.text)
        tree.add(
          new Text({
            x: member.x + shape.x + 6,
            y: member.y + shape.y + 4,
            width: Math.max(12, shape.width - 12),
            height: Math.max(14, shape.height - 8),
            text: shape.text,
            fontSize: shape.fontSize ?? 12,
            fill: shape.textColor ? `#${shape.textColor}` : "#FFFFFF",
            textAlign: "center",
            verticalAlign: "middle",
            overflow: "ellipsis",
          }),
        );
    }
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
    tree.add(
      new LeaferPath({
        x: member.x,
        y: member.y,
        path: `M ${link.x1} ${link.y1} L ${link.x1} ${(link.y1 + link.y2) / 2} L ${link.x2} ${(link.y1 + link.y2) / 2} L ${link.x2} ${link.y2}`,
        stroke: LINK,
        strokeWidth: 1.5,
      }),
    );
  }

  for (const [index, box] of boxes.entries()) {
    tree.add(
      new Rect({
        x: member.x + box.x,
        y: member.y + box.y,
        width: box.width,
        height: box.height,
        fill: `#${box.fill}`,
        stroke: "#FFFFFF",
        strokeWidth: 1,
        cornerRadius: 6,
      }),
    );
    tree.add(
      new Text({
        x: member.x + box.x + 6,
        y: member.y + box.y + 4,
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
