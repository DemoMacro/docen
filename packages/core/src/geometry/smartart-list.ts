import type { LayoutDrawingMember, LayoutSmartArtNode } from "@docen/layout";

type SmartArtMember = Extract<LayoutDrawingMember, { kind: "smartArt" }>;
type DrawingShape = NonNullable<SmartArtMember["drawingShapes"]>[number];

export interface ListItemStyle {
  fill?: string;
  textColor?: string;
  preset?: string;
  adjustmentValues?: DrawingShape["adjustmentValues"];
  bullets?: boolean;
}

function descendantLabels(nodes: readonly LayoutSmartArtNode[]): string[] {
  return nodes.flatMap((node) => [node.text ?? "", ...descendantLabels(node.children ?? [])]);
}

export function verticalListShapes(
  nodes: readonly LayoutSmartArtNode[],
  width: number,
  height: number,
  reversed: boolean,
  fill: string,
  styles: readonly ListItemStyle[],
): DrawingShape[] {
  if (nodes.length === 0 || width <= 0 || height <= 0) return [];
  const rowHeight = height / (nodes.length + (nodes.length - 1) * 0.05);
  const parentWidth = width * 0.36;
  const detailWidth = width - parentWidth;
  const detailHeight = rowHeight * 0.8;
  const detailLeft = reversed ? 0 : parentWidth;
  const parentLeft = reversed ? detailWidth : 0;
  return nodes.flatMap((node, index): DrawingShape[] => {
    const y = rowHeight * index * 1.05;
    const parent: DrawingShape = {
      x: parentLeft,
      y,
      width: parentWidth,
      height: rowHeight,
      text: node.text ?? "",
      fontSize: Math.min((65 * 4) / 3, rowHeight * 0.63, parentWidth / 3),
      fill: node.fill ?? fill,
      lineColor: null,
      preset: "roundRect",
    };
    if (!node.children?.length) return [parent];

    const style = styles[index];
    const labels = descendantLabels(node.children).filter((text) => text.trim() !== "");
    const text = labels
      .map((label) => (style?.bullets === false ? label : `• ${label}`))
      .join("\n");
    const fontSize = Math.min((65 * 4) / 3, (detailHeight * 0.48) / Math.max(1, labels.length));
    return [
      {
        x: detailLeft + (detailWidth - detailHeight) / 2,
        y: y + (rowHeight - detailWidth) / 2,
        width: detailHeight,
        height: detailWidth,
        rotation: reversed ? -90 : 90,
        textRotation: reversed ? 90 : -90,
        textAlign: reversed ? "right" : "left",
        text,
        fontSize,
        fill: style?.fill ?? "D6DFEE",
        textColor: style?.textColor ?? "000000",
        lineColor: null,
        preset: style?.preset ?? "round2SameRect",
        adjustmentValues: style?.adjustmentValues,
      },
      parent,
    ];
  });
}
