import type { LayoutDrawingMember, LayoutSmartArtNode } from "@docen/layout";
import type { StyleLabelOptions } from "@office-open/core/smartart";
import type { FormatSchemeOptions } from "@office-open/core/theme";

import { transformColor } from "../paint/color-transform";
import { outerShadowOf } from "./drawing-props";
import { projectGradient } from "./gradient";
import { schemeTokenOf, type ThemeColors } from "./theme-colors";

type SmartArtMember = Extract<LayoutDrawingMember, { kind: "smartArt" }>;
type DrawingShape = NonNullable<SmartArtMember["drawingShapes"]>[number];

export interface EquationStyle {
  textColor?: string;
  operatorFill?: string;
  operandStyle?: StyleLabelOptions["style"];
  operatorStyle?: StyleLabelOptions["style"];
}

function equationPaint(
  base: string,
  size: number,
  style: StyleLabelOptions["style"],
  theme: FormatSchemeOptions | undefined,
  colors: ThemeColors | undefined,
): Pick<DrawingShape, "fill" | "shadow"> {
  const gradient = theme?.fillStyles[(style?.fillReference?.index ?? 0) - 1];
  const effects = theme?.effectStyles[(style?.effectReference?.index ?? 0) - 1]?.effects;
  const fill =
    typeof gradient === "object" && gradient.type === "gradient"
      ? projectGradient(gradient, size, size, (color) => {
          const token =
            typeof color === "string" ? color : "value" in color ? color.value : undefined;
          if (!token) return undefined;
          const hex = token === "phClr" ? base : schemeTokenOf(token, colors, token);
          if (!/^[\da-f]{6}$/i.test(hex)) return undefined;
          const resolved = transformColor(
            hex,
            typeof color === "object" ? color.transforms : undefined,
          );
          const alpha =
            resolved.alpha < 1
              ? Math.round(resolved.alpha * 255)
                  .toString(16)
                  .padStart(2, "0")
              : "";
          return `#${resolved.color}${alpha}`;
        })
      : undefined;
  const shadow = outerShadowOf(effects);
  return { fill: fill ?? base, ...(shadow ? { shadow } : {}) };
}

export function equationShapes(
  nodes: readonly LayoutSmartArtNode[],
  width: number,
  height: number,
  reversed: boolean,
  fill: string,
  styles: readonly EquationStyle[],
  theme?: FormatSchemeOptions,
  colors?: ThemeColors,
): DrawingShape[] {
  if (nodes.length === 0 || width <= 0 || height <= 0) return [];
  const operatorRatio = 0.58;
  const gapRatio = operatorRatio * 0.14;
  const totalRatio = nodes.length + (nodes.length - 1) * (operatorRatio + gapRatio * 2);
  const diameter = Math.min(height, width / totalRatio);
  const operatorSize = diameter * operatorRatio;
  const gap = diameter * gapRatio;
  const left = (width - diameter * totalRatio) / 2;
  const shapes: DrawingShape[] = [];
  let x = left;
  for (const [index, node] of nodes.entries()) {
    const style = styles[index];
    const nodeFill = node.fill ?? fill;
    shapes.push({
      x: reversed ? width - x - diameter : x,
      y: (height - diameter) / 2,
      width: diameter,
      height: diameter,
      text: node.text ?? "",
      fontSize: Math.min((65 * 4) / 3, diameter * 0.48),
      ...equationPaint(nodeFill, diameter, style?.operandStyle, theme, colors),
      textColor: style?.textColor ?? "000000",
      lineColor: null,
      preset: "ellipse",
    });
    x += diameter + gap;
    if (index === nodes.length - 1) break;
    shapes.push({
      x: reversed ? width - x - operatorSize : x,
      y: (height - operatorSize) / 2,
      width: operatorSize,
      height: operatorSize,
      text: "",
      ...equationPaint(
        style?.operatorFill ?? nodeFill,
        operatorSize,
        style?.operatorStyle,
        theme,
        colors,
      ),
      lineColor: null,
      preset: index === nodes.length - 2 ? "mathEqual" : "mathPlus",
    });
    x += operatorSize + gap;
  }
  return shapes;
}
