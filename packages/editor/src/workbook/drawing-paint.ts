import {
  lineEndMembersOf,
  SCHEME_SLOTS,
  strokePropsOf,
  type ThemeColors,
} from "@docen/core/geometry";
import type { PictureOptions, WorkbookOptions, WorksheetOptions } from "@office-open/xlsx";
import type { IGroup } from "leafer-ui";

import {
  worksheetConnectorVisualOf,
  worksheetDrawingBoxOf,
  worksheetDrawingIntersectsViewport,
  worksheetGroupVisualsOf,
  worksheetPictureSourceOf,
  worksheetShapeVisualOf,
  worksheetSmartArtMemberOf,
  type WorksheetDrawingMetrics,
  type WorksheetPictureVisual,
  type WorksheetShapeVisual,
} from "./drawings";

type PaintRuntime = Pick<
  typeof import("@docen/core/paint"),
  "paintChartMember" | "paintChartExMember" | "paintSmartArt"
> & {
  readonly leafer: typeof import("leafer-ui");
  readonly smartArtMember: typeof import("@docen/pptx").smartArtMember;
};

type WorksheetSmartArtOptions = NonNullable<WorksheetOptions["smartArts"]>[number];
type WorksheetShapeOptions = NonNullable<WorksheetOptions["shapes"]>[number];
type WorksheetConnectorOptions = NonNullable<WorksheetOptions["connectors"]>[number];
type WorksheetGroupOptions = NonNullable<WorksheetOptions["groups"]>[number];
type WorksheetDrawing =
  | { kind: "picture"; options: PictureOptions }
  | { kind: "chart"; options: NonNullable<WorksheetOptions["charts"]>[number] }
  | { kind: "chartEx"; options: NonNullable<WorksheetOptions["chartExs"]>[number] }
  | { kind: "smartArt"; options: WorksheetSmartArtOptions }
  | { kind: "shape"; options: WorksheetShapeOptions }
  | { kind: "connector"; options: WorksheetConnectorOptions }
  | { kind: "group"; options: WorksheetGroupOptions };

export function paintWorksheetDrawings(
  tree: IGroup,
  runtime: PaintRuntime,
  sheet: WorksheetOptions,
  drawingMetrics: WorksheetDrawingMetrics,
  viewport: { readonly width: number; readonly height: number },
  theme?: WorkbookOptions["theme"],
): void {
  const { Image, Rect } = runtime.leafer;
  const drawings: WorksheetDrawing[] = [];
  const themeColors: ThemeColors = {};
  if (sheet.smartArts?.length && theme?.colorScheme) {
    for (const slot of SCHEME_SLOTS) {
      const value = theme.colorScheme[slot];
      const hex = typeof value === "string" ? value : value?.lastClr;
      if (hex) themeColors[slot] = hex;
    }
  }
  for (const options of sheet.images ?? []) drawings.push({ kind: "picture", options });
  for (const options of sheet.charts ?? []) drawings.push({ kind: "chart", options });
  for (const options of sheet.chartExs ?? []) drawings.push({ kind: "chartEx", options });
  for (const options of sheet.smartArts ?? []) drawings.push({ kind: "smartArt", options });
  for (const options of sheet.shapes ?? []) drawings.push({ kind: "shape", options });
  for (const options of sheet.connectors ?? []) drawings.push({ kind: "connector", options });
  for (const options of sheet.groups ?? []) drawings.push({ kind: "group", options });
  drawings.sort(
    (left, right) => (left.options.zOrder ?? Infinity) - (right.options.zOrder ?? Infinity),
  );
  for (const drawing of drawings) {
    const box = worksheetDrawingBoxOf(drawing.options, drawingMetrics);
    if (!worksheetDrawingIntersectsViewport(box, viewport.width, viewport.height)) continue;
    if (drawing.kind === "picture") {
      const src = worksheetPictureSourceOf(drawing.options);
      if (src)
        tree.add(
          new Image({
            ...box,
            url: src,
            hittable: false,
          }),
        );
      else
        tree.add(
          new Rect({
            ...box,
            fill: "#f2f2f2",
            stroke: "#808080",
            strokeWidth: 1,
            hittable: false,
          }),
        );
    } else if (drawing.kind === "chart") {
      runtime.paintChartMember(tree, { kind: "chart", ...box, chart: drawing.options });
    } else if (drawing.kind === "chartEx") {
      runtime.paintChartExMember(tree, { kind: "chartEx", ...box, chartEx: drawing.options });
    } else if (drawing.kind === "smartArt") {
      runtime.paintSmartArt(
        tree,
        worksheetSmartArtMemberOf(drawing.options, drawingMetrics, (smartArt, transform) =>
          runtime.smartArtMember(smartArt, transform, undefined, themeColors, theme?.formatScheme),
        ),
      );
    } else if (drawing.kind === "shape") {
      paintShape(runtime.leafer, tree, worksheetShapeVisualOf(drawing.options, drawingMetrics));
    } else if (drawing.kind === "connector") {
      paintShape(runtime.leafer, tree, worksheetConnectorVisualOf(drawing.options, drawingMetrics));
    } else if (drawing.kind === "group") {
      for (const visual of worksheetGroupVisualsOf(drawing.options, drawingMetrics)) {
        if (visual.kind === "picture") paintPicture(runtime.leafer, tree, visual);
        else paintShape(runtime.leafer, tree, visual);
      }
    }
  }
}

function paintShape(
  leafer: typeof import("leafer-ui"),
  tree: IGroup,
  visual: WorksheetShapeVisual,
): void {
  const { Ellipse, Group, Line, Path, Rect, Text } = leafer;
  const mirrored = visual.flipHorizontal === true || visual.flipVertical === true;
  const target = mirrored
    ? new Group({
        x: visual.flipHorizontal ? visual.x + visual.width : visual.x,
        y: visual.flipVertical ? visual.y + visual.height : visual.y,
        ...(visual.flipHorizontal ? { scaleX: -1 } : {}),
        ...(visual.flipVertical ? { scaleY: -1 } : {}),
      })
    : tree;
  if (mirrored) tree.add(target);
  const x = mirrored ? 0 : visual.x;
  const y = mirrored ? 0 : visual.y;
  const stroke = visual.line
    ? strokePropsOf({
        px: visual.line.width,
        ...(visual.line.color ? { color: visual.line.color } : {}),
        ...(visual.line.cap ? { cap: visual.line.cap } : {}),
        ...(visual.line.join ? { join: visual.line.join } : {}),
        ...(visual.line.dash ? { dash: visual.line.dash } : {}),
      })
    : {};
  const fill = visual.fill ? `#${visual.fill}` : "transparent";
  const transform = visual.rotation ? { rotation: visual.rotation } : {};
  if (visual.kind === "connector") {
    target.add(
      new Line({
        points: [x, y, x + visual.width, y + visual.height],
        ...stroke,
        ...transform,
      }),
    );
    if (visual.line) {
      for (const arrow of lineEndMembersOf(
        {
          px: visual.line.width,
          ...(visual.line.color ? { color: visual.line.color } : {}),
          ...(visual.line.headEnd ? { headEnd: visual.line.headEnd } : {}),
          ...(visual.line.tailEnd ? { tailEnd: visual.line.tailEnd } : {}),
        },
        0,
        0,
        visual.width,
        visual.height,
      )) {
        if (arrow.kind !== "path") continue;
        target.add(
          new Path({
            x: x + arrow.x,
            y: y + arrow.y,
            width: arrow.width,
            height: arrow.height,
            path: arrow.d,
            fill:
              typeof arrow.fill === "string" ? `#${arrow.fill.replace(/^#/, "")}` : "transparent",
            ...(arrow.line
              ? {
                  stroke: arrow.line.color ? `#${arrow.line.color}` : "#000000",
                  strokeWidth: arrow.line.px,
                }
              : {}),
            ...transform,
          }),
        );
      }
    }
    return;
  }
  if (visual.path) {
    target.add(
      new Path({
        x,
        y,
        width: visual.width,
        height: visual.height,
        path: visual.path,
        fill,
        ...stroke,
        ...transform,
      }),
    );
  } else if (visual.preset === "ellipse") {
    target.add(
      new Ellipse({
        x,
        y,
        width: visual.width,
        height: visual.height,
        fill,
        ...stroke,
        ...transform,
      }),
    );
  } else {
    target.add(
      new Rect({
        x,
        y,
        width: visual.width,
        height: visual.height,
        fill,
        cornerRadius: visual.preset === "roundRect" ? 6 : 0,
        ...stroke,
        ...transform,
      }),
    );
  }
  if (visual.text)
    target.add(
      new Text({
        x: x + 6,
        y: y + 4,
        width: Math.max(12, visual.width - 12),
        height: Math.max(14, visual.height - 8),
        text: visual.text,
        fill: "#000000",
        textAlign: "center",
        verticalAlign: "middle",
        overflow: "ellipsis",
        hittable: false,
        ...transform,
      }),
    );
}

function paintPicture(
  leafer: typeof import("leafer-ui"),
  tree: IGroup,
  visual: WorksheetPictureVisual,
): void {
  const { Group, Image, Rect } = leafer;
  const mirrored = visual.flipHorizontal === true || visual.flipVertical === true;
  const target = mirrored
    ? new Group({
        x: visual.flipHorizontal ? visual.x + visual.width : visual.x,
        y: visual.flipVertical ? visual.y + visual.height : visual.y,
        ...(visual.flipHorizontal ? { scaleX: -1 } : {}),
        ...(visual.flipVertical ? { scaleY: -1 } : {}),
      })
    : tree;
  if (mirrored) tree.add(target);
  const x = mirrored ? 0 : visual.x;
  const y = mirrored ? 0 : visual.y;
  const transform = visual.rotation ? { rotation: visual.rotation } : {};
  if (visual.source)
    target.add(
      new Image({
        x,
        y,
        width: visual.width,
        height: visual.height,
        url: visual.source,
        ...transform,
      }),
    );
  else
    target.add(
      new Rect({
        x,
        y,
        width: visual.width,
        height: visual.height,
        fill: "#f2f2f2",
        stroke: "#808080",
        strokeWidth: 1,
        ...transform,
        hittable: false,
      }),
    );
}
