import type { LayoutDrawingFill } from "@docen/layout";
import type { FillOptions, GradientStopOptions } from "@office-open/core/drawing";

export function gradientStopPositionOf(position: GradientStopOptions["position"]): number {
  return typeof position === "string" ? Number.parseFloat(position) : position;
}

export function projectGradient(
  fill: Extract<FillOptions, { type: "gradient" }>,
  width: number,
  height: number,
  colorOf: (color: GradientStopOptions["color"]) => string | undefined,
): Extract<LayoutDrawingFill, { type: "linear" | "radial" }> | undefined {
  const shorthand = "options" in fill ? undefined : fill;
  const options = "options" in fill ? fill.options : fill;
  const stops = (options.stops ?? []).flatMap((stop) => {
    const color = colorOf(stop.color);
    return color ? [{ offset: gradientStopPositionOf(stop.position) / 100, color }] : [];
  });
  if (stops.length < 2) return undefined;
  const shade = "options" in fill ? fill.options.shade : undefined;
  const path = shorthand?.path ?? (shade && "path" in shade ? shade.path : undefined);
  if (path) {
    return {
      type: "radial",
      from: { x: width / 2, y: height / 2 },
      to: { x: width / 2, y: height },
      stops,
    };
  }
  const angle = shorthand?.angle ?? (shade && "angle" in shade ? shade.angle : undefined) ?? 0;
  const theta = (angle * Math.PI) / 180;
  const cos = Math.cos(theta);
  const sin = Math.sin(theta);
  const halfLength = (width * Math.abs(cos) + height * Math.abs(sin)) / 2;
  return {
    type: "linear",
    from: { x: width / 2 - cos * halfLength, y: height / 2 - sin * halfLength },
    to: { x: width / 2 + cos * halfLength, y: height / 2 + sin * halfLength },
    stops,
  };
}
