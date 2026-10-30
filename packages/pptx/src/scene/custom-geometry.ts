import { arcToSegments } from "@docen/core/geometry";
import type { GeometryGuide } from "@office-open/core";
import type { CustomGeometryOptions, PathCommand } from "@office-open/core/drawing";

export interface CustomGeometryOutline {
  d: string;
  fill: boolean;
  stroke: boolean;
}

const DEG = 60000;

/** ECMA-376 geometry-guide frame. CustGeom guides use the path's own
 *  coordinate space, matching the preset evaluator's path handling. */
function guideFrame(
  adjustmentValues: readonly GeometryGuide[] | undefined,
  guides: readonly GeometryGuide[] | undefined,
  width: number,
  height: number,
): Map<string, number> {
  const shortSide = Math.min(width, height);
  const values = new Map<string, number>([
    ["l", 0],
    ["t", 0],
    ["r", width],
    ["b", height],
    ["w", width],
    ["h", height],
    ["hc", width / 2],
    ["vc", height / 2],
    ["ls", Math.max(width, height)],
    ["ss", shortSide],
    ...[2, 3, 4, 5, 6, 8, 10, 32].map((divisor) => [`wd${divisor}`, width / divisor] as const),
    ...[2, 3, 4, 5, 6, 8].map((divisor) => [`hd${divisor}`, height / divisor] as const),
    ...[2, 4, 6, 8, 16, 32].map((divisor) => [`ssd${divisor}`, shortSide / divisor] as const),
    ["cd2", 180 * DEG],
    ["cd4", 90 * DEG],
    ["cd8", 45 * DEG],
    ["3cd4", 270 * DEG],
    ["3cd8", 135 * DEG],
    ["5cd8", 225 * DEG],
    ["7cd8", 315 * DEG],
  ]);

  const operand = (token: string | undefined): number => {
    const literal = Number(token);
    return Number.isNaN(literal) ? (values.get(token ?? "") ?? 0) : literal;
  };

  const formula = (operation: string, left: number, middle: number, right: number): number => {
    switch (operation) {
      case "*/":
        return right === 0 ? 0 : (left * middle) / right;
      case "+-":
        return left + middle - right;
      case "+/":
        return right === 0 ? 0 : (left + middle) / right;
      case "?:":
        return left > 0 ? middle : right;
      case "abs":
        return Math.abs(left);
      case "at2":
        return ((Math.atan2(middle, left) * 180) / Math.PI) * DEG;
      case "cat2":
        return left * Math.cos(Math.atan2(right, middle));
      case "sat2":
        return left * Math.sin(Math.atan2(right, middle));
      case "cos":
        return left * Math.cos(middle / DEG);
      case "sin":
        return left * Math.sin(middle / DEG);
      case "tan":
        return left * Math.tan(middle / DEG);
      case "max":
        return Math.max(left, middle);
      case "min":
        return Math.min(left, middle);
      case "mod":
        return Math.sqrt(left ** 2 + middle ** 2 + right ** 2);
      case "pin":
        return Math.max(left, Math.min(middle, right));
      case "sqrt":
        return Math.sqrt(left);
      default:
        return left;
    }
  };

  for (const { name, formula: source } of adjustmentValues ?? []) {
    if (!name) continue;
    const tokens = source.trim().split(/\s+/);
    values.set(
      name,
      formula(tokens[0] ?? "val", operand(tokens[1]), operand(tokens[2]), operand(tokens[3])),
    );
  }
  for (const { name, formula: source } of guides ?? []) {
    if (!name) continue;
    const tokens = source.trim().split(/\s+/);
    values.set(
      name,
      formula(tokens[0] ?? "val", operand(tokens[1]), operand(tokens[2]), operand(tokens[3])),
    );
  }
  return values;
}

const pointOf = (
  point: { x: string; y: string },
  guides: Map<string, number>,
): [number, number] | null => {
  const x = Number(point.x);
  const y = Number(point.y);
  const resolvedX = Number.isNaN(x) ? guides.get(point.x) : x;
  const resolvedY = Number.isNaN(y) ? guides.get(point.y) : y;
  return resolvedX == null || resolvedY == null ? null : [resolvedX, resolvedY];
};

const commandData = (
  command: PathCommand,
  guides: Map<string, number>,
  scaleX: number,
  scaleY: number,
  cursor: { x: number; y: number },
): string | null => {
  const point = (value: { x: string; y: string }): string | null => {
    const resolved = pointOf(value, guides);
    if (!resolved) return null;
    cursor.x = resolved[0];
    cursor.y = resolved[1];
    return `${(resolved[0] * scaleX).toFixed(3)} ${(resolved[1] * scaleY).toFixed(3)}`;
  };

  switch (command.command) {
    case "moveTo":
    case "lineTo": {
      const data = point(command.point);
      return data && ` ${command.command === "moveTo" ? "M" : "L"} ${data}`;
    }
    case "quadBezTo":
    case "cubicBezTo": {
      const marker = command.command === "quadBezTo" ? "Q" : "C";
      const points: string[] = [];
      for (const value of command.points) {
        const data = point(value);
        if (!data) return null;
        points.push(data);
      }
      return ` ${marker} ${points.join(" ")}`;
    }
    case "close":
      return " Z";
    case "arcTo": {
      const widthRadius = Number(command.widthRadius);
      const heightRadius = Number(command.heightRadius);
      const startAngle = Number(command.startAngle);
      const sweepAngle = Number(command.sweepAngle);
      if (
        !Number.isFinite(widthRadius) ||
        !Number.isFinite(heightRadius) ||
        !Number.isFinite(startAngle) ||
        !Number.isFinite(sweepAngle)
      ) {
        return null;
      }
      const start = (startAngle / DEG) * (Math.PI / 180);
      const sweep = (sweepAngle / DEG) * (Math.PI / 180);
      let data = "";
      for (const segment of arcToSegments(
        cursor.x,
        cursor.y,
        widthRadius,
        heightRadius,
        start,
        sweep,
      )) {
        data += ` C ${(segment.c1x * scaleX).toFixed(3)} ${(segment.c1y * scaleY).toFixed(3)} ${
          segment.c2x * scaleX
        } ${(segment.c2y * scaleY).toFixed(3)} ${(segment.x * scaleX).toFixed(3)} ${
          segment.y * scaleY
        }`;
        cursor.x = segment.x;
        cursor.y = segment.y;
      }
      return data;
    }
  }
};

/** CT_CustomGeometry2D paths → the renderer-native outline contract. Literal
 *  and guide coordinates scale from each path's declared space into the box. */
export function customGeometryOutlines(
  geometry: CustomGeometryOptions | undefined,
  width: number,
  height: number,
): CustomGeometryOutline[] {
  if (!geometry) return [];
  const outlines: CustomGeometryOutline[] = [];
  for (const path of geometry.pathList ?? []) {
    const pathWidth = path.w && path.w > 0 ? path.w : width;
    const pathHeight = path.h && path.h > 0 ? path.h : height;
    if (!pathWidth || !pathHeight) continue;
    const scaleX = width / pathWidth;
    const scaleY = height / pathHeight;
    const guides = guideFrame(geometry.adjustmentValues, geometry.guides, pathWidth, pathHeight);
    const cursor = { x: 0, y: 0 };
    const commands = (path.commands ?? []).map((command) =>
      commandData(command, guides, scaleX, scaleY, cursor),
    );
    if (commands.some((command) => command == null) || commands.length === 0) continue;
    outlines.push({
      d: (commands as string[]).join("").trim(),
      fill: path.fill !== "none",
      stroke: path.stroke !== false,
    });
  }
  return outlines;
}
