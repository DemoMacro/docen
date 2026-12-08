import type { View3DOptions } from "@office-open/core/chart";

export type PlotPoint = [x: number, y: number, z: number];

interface ProjectedPoint {
  x: number;
  y: number;
  depth: number;
}

interface PlotVolume {
  x: number;
  y: number;
  width: number;
  height: number;
  depth: number;
}

type ProjectPoint = (point: PlotPoint) => ProjectedPoint;

function verticesOf(min: PlotPoint, max: PlotPoint): PlotPoint[] {
  return [
    [min[0], min[1], min[2]],
    [max[0], min[1], min[2]],
    [max[0], max[1], min[2]],
    [min[0], max[1], min[2]],
    [min[0], min[1], max[2]],
    [max[0], min[1], max[2]],
    [max[0], max[1], max[2]],
    [min[0], max[1], max[2]],
  ];
}

export function projectChartVolume(plot: PlotVolume, view: View3DOptions): ProjectPoint {
  const height = (view.hPercent ?? 100) / 100;
  const pitch = ((view.rotX ?? 15) * Math.PI) / 180;
  const yaw = ((view.rotY ?? 20) * Math.PI) / 180;
  const cosX = Math.cos(pitch);
  const sinX = Math.sin(pitch);
  const cosY = Math.cos(yaw);
  const sinY = Math.sin(yaw);
  const perspective = view.rAngAx ? 0 : (view.perspective ?? 30);
  const radius = Math.hypot(plot.width, plot.height * height, plot.depth) / 2;
  const distance = perspective > 0 ? radius / Math.sin((perspective * Math.PI) / 360) : Infinity;

  function project([plotX, plotY, plotZ]: PlotPoint): ProjectedPoint {
    const x = plotX - plot.width / 2;
    const y = (plotY - plot.height / 2) * height;
    const z = plotZ - plot.depth / 2;
    const turned = z * cosY - x * sinY;
    const depth = view.rAngAx ? turned + cosY * sinX * y : y * sinX + turned * cosX;
    const scale = Number.isFinite(distance) ? distance / (distance + depth) : 1;
    return {
      x: (x * cosY + z * sinY) * scale,
      y: (view.rAngAx ? y - z * sinX : y * cosX - turned * sinX) * scale,
      depth,
    };
  }

  const corners = verticesOf([0, 0, 0], [plot.width, plot.height, plot.depth]).map(project);
  const left = Math.min(...corners.map((corner) => corner.x));
  const top = Math.min(...corners.map((corner) => corner.y));
  const width = Math.max(...corners.map((corner) => corner.x)) - left;
  const fitHeight = Math.max(...corners.map((corner) => corner.y)) - top;
  const scale = Math.min(plot.width / width, plot.height / fitHeight);
  const offsetX = plot.x + (plot.width - width * scale) / 2;
  const offsetY = plot.y + (plot.height - fitHeight * scale) / 2;
  return (point) => {
    const projected = project(point);
    return {
      x: offsetX + (projected.x - left) * scale,
      y: offsetY + (projected.y - top) * scale,
      depth: projected.depth,
    };
  };
}

const CUBOID_FACES = [
  { corners: [0, 1, 2, 3], shade: 0 },
  { corners: [5, 4, 7, 6], shade: 0 },
  { corners: [0, 3, 7, 4], shade: -18 },
  { corners: [1, 5, 6, 2], shade: -18 },
  { corners: [0, 4, 5, 1], shade: 16 },
  { corners: [3, 2, 6, 7], shade: -25 },
];

export function cuboidFaces(
  project: ProjectPoint,
  min: PlotPoint,
  max: PlotPoint,
): {
  points: [number, number][];
  depth: number;
  shade: number;
}[] {
  const vertices = verticesOf(min, max).map(project);
  return CUBOID_FACES.flatMap(({ corners, shade }) => {
    const face = corners.map((corner) => vertices[corner]!);
    const [first, second, third] = face;
    const area =
      (second!.x - first!.x) * (third!.y - first!.y) -
      (second!.y - first!.y) * (third!.x - first!.x);
    if (area <= 1e-6) return [];
    const points = face.map(({ x, y }): [number, number] => [x, y]);
    return [
      { points, depth: face.reduce((sum, point) => sum + point.depth, 0) / face.length, shade },
    ];
  });
}
