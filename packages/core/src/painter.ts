/**
 * Scene painter — walks a laid-out page (the @docen/layout result) and builds
 * the LeaferJS tree. The layout engine owns ALL geometry; painting positions
 * what it is given and never measures. Text elements carry explicit width AND
 * height — Leafer never paints an element whose height is still 0.
 *
 * @module
 */
import type {
  FlowItem,
  FlowPageSegment,
  LaidOutBlock,
  LaidOutFootnoteArea,
  LaidOutStackItem,
} from "@docen/layout";
import { columnBoxesOf, flowBoxForSegment } from "@docen/layout";
import { Group, Line, Rect, Text, type IGroup } from "leafer-ui";

import type { PaintColumn, PaintContext } from "./paint/context";
import { paintBreakRow, paintParagraph } from "./paint/paragraph";
import { paintTable } from "./paint/table";

export * from "./paint/context";
export * from "./paint/image";
export * from "./paint/drawing";
export * from "./paint/table";
export * from "./paint/paragraph";

export function paintScene(
  tree: IGroup,
  items: readonly FlowItem[],
  ctx: PaintContext,
  segments?: readonly FlowPageSegment[],
): void {
  // One content-positioned group holds the item leaves (origin = the content
  // box origin) — per-item repaint hangs the same walk on per-item groups at
  // their flow positions instead (see paintItem). Deferred floats still land
  // page-local in the caller's tree, so the target rides the context.
  const content = new Group({ x: ctx.flow.contentLeftPx, y: ctx.flow.contentTopPx });
  tree.add(content);
  const ictx: PaintContext = {
    ...ctx,
    origin: { x: ctx.flow.contentLeftPx, y: ctx.flow.contentTopPx },
    floatsTarget: { behind: tree, body: tree },
  };
  const sceneSegments = segments ?? [
    {
      section: 0,
      topPx: 0,
      bottomPx: 0,
      startItem: 0,
      endItemExclusive: items.length,
      columns: ctx.columns,
    },
  ];
  for (const segment of sceneSegments) {
    const segmentCtx: PaintContext = {
      ...ictx,
      flow: flowBoxForSegment(ctx.flow, segment),
      columns: segment.columns,
    };
    for (const item of items.slice(segment.startItem, segment.endItemExclusive)) {
      paintItem(content, item, segmentCtx);
    }
  }
}

/** Paint one flow item relative to the group content hangs from (ctx.origin —
 *  paintScene pins it at the content box, per-item repaint at the item's flow
 *  position): leaves land group-local, so an unchanged item repaints by a
 *  group translation alone. */
export function paintItem(tree: IGroup, item: FlowItem, ctx: PaintContext): void {
  const x = ctx.flow.contentLeftPx + (item.xPx ?? 0) - (ctx.origin?.x ?? 0);
  const y = ctx.flow.contentTopPx + item.yPx - (ctx.origin?.y ?? 0);
  const cols = columnBoxesOf(ctx.flow.contentWidthPx, ctx.columns);
  paintBlock(
    tree,
    item.block,
    x,
    y,
    ctx,
    // A multi-column item paints within its column box: shading fills,
    // paragraph borders and the break rows' rules span the column, not the
    // whole content width (the table walk threads its cell width the same
    // way). The interval match survives float drift between the flow's
    // stamped x and the boxes recomputed here.
    item.xPx != null
      ? {
          width:
            cols.find((c) => item.xPx! >= c.xPx - 0.01 && item.xPx! < c.xPx + c.widthPx)?.widthPx ??
            cols[0]!.widthPx,
          inCell: false,
        }
      : undefined,
  );
}

/** Paint the document grid (Word's View → Gridlines): one horizontal rule
 *  every `linePitchPx` across the content box — the pitch the docGrid snaps
 *  body lines to, so the overlay shows why lines sit where they sit. */
export function paintGridlines(tree: IGroup, ctx: PaintContext): void {
  const pitch = ctx.flow.linePitchPx;
  if (!ctx.showGridlines || !pitch || pitch <= 0) return;
  const left = ctx.flow.contentLeftPx;
  const right = left + ctx.flow.contentWidthPx;
  for (
    let y = ctx.flow.contentTopPx;
    y <= ctx.flow.contentTopPx + ctx.flow.contentHeightPx;
    y += pitch
  ) {
    tree.add(
      new Line({
        points: [left, y, right, y],
        stroke: "#c5d3ee",
        strokeWidth: 1,
        hittable: false,
      }),
    );
  }
}

/** Paint this page's footnotes at the bottom of the content box:
 *  the separator line (Word default: 2 inches = 192 px, 1px stroke) followed
 *  by each laid footnote note. */
export function paintFootnotes(
  tree: IGroup,
  footnotes: LaidOutFootnoteArea | undefined,
  ctx: PaintContext,
): void {
  if (!footnotes || footnotes.items.length === 0) return;
  // Footnote separator line: 10px below the top of the footnote area
  const sepY = ctx.flow.contentTopPx + footnotes.yPx + 10;
  const sepX = ctx.flow.contentLeftPx;
  tree.add(
    new Line({
      points: [sepX, sepY, sepX + footnotes.separatorWidthPx, sepY],
      stroke: "#000000",
      strokeWidth: 1,
      hittable: false,
    }),
  );
  for (const item of footnotes.items) {
    paintBlock(
      tree,
      item.block,
      ctx.flow.contentLeftPx,
      ctx.flow.contentTopPx + footnotes.yPx + item.yPx,
      ctx,
    );
  }
}

/** Paint the section's column separator lines (w:cols/@w:sep) — one vertical
 *  line centered in each gap between neighboring columns, spanning the
 *  content box. */
export function paintColumnSeparators(
  tree: IGroup,
  ctx: PaintContext,
  segments?: readonly FlowPageSegment[],
): void {
  const paintSegment = (segment?: FlowPageSegment): void => {
    const cols = segment ? segment.columns : ctx.columns;
    if (!cols?.separate || cols.count < 2) return;
    const flow = flowBoxForSegment(ctx.flow, segment);
    const boxes = columnBoxesOf(flow.contentWidthPx, cols);
    const top = flow.contentTopPx + (segment?.topPx ?? 0);
    const bottom = flow.contentTopPx + (segment ? segment.bottomPx : flow.contentHeightPx);
    for (let i = 0; i < boxes.length - 1; i++) {
      const x = flow.contentLeftPx + boxes[i]!.xPx + boxes[i]!.widthPx + cols.spacePx / 2;
      tree.add(
        new Line({
          points: [x, top, x, bottom],
          stroke: "#000000",
          strokeWidth: 1,
          hittable: false,
        }),
      );
    }
  };
  if (segments?.length) {
    for (const segment of segments) paintSegment(segment);
    return;
  }
  paintSegment();
}

/** Paint this page's line numbers (w:lnNumType) in the left margin — each
 *  number's right edge sits `distancePx` left of the text margin and its box
 *  top aligns with the counted line's text box (same strut size, so the
 *  baselines agree). Auto placement (w:distance omitted, `distancePx: null` —
 *  the OOXML default) keeps a small fixed gap from the text margin — about
 *  the midpoint of the stage's crop-mark leg, where the number reads as
 *  beside the text, not stranded mid-margin.
 *  The marks arrive pre-counted from the stage; painting never measures
 *  beyond the label box. */
export function paintLineNumbers(tree: IGroup, ctx: PaintContext): void {
  const ln = ctx.lineNumbers;
  if (!ln || ln.marks.length === 0) return;
  const widest = Math.max(...ln.marks.map((m) => m.sizePx));
  const boxWidth = Math.max(...ln.marks.map((m) => String(m.num).length)) * widest * 0.62;
  for (const mark of ln.marks) {
    const left = mark.contentLeftPx ?? ctx.flow.contentLeftPx;
    const distance = mark.distancePx === undefined ? ln.config.distancePx : mark.distancePx;
    tree.add(
      new Text({
        x: distance == null ? Math.max(0, left - 12 - boxWidth) : left - distance - boxWidth,
        y: ctx.flow.contentTopPx + mark.yPx,
        width: boxWidth,
        height: mark.sizePx * 1.4,
        text: String(mark.num),
        fill: "#000000",
        fontSize: mark.sizePx,
        textAlign: "right",
      }),
    );
  }
}

/** Paint a pre-laid header/footer stack at its page position. */
export function paintFurnitureStack(
  tree: IGroup,
  stack: readonly LaidOutStackItem[],
  x: number,
  y: number,
  ctx: PaintContext,
): void {
  for (const item of stack) {
    paintBlock(tree, item.block, x, y + item.yPx, ctx);
  }
}

export function paintBlock(
  tree: IGroup,
  block: LaidOutBlock,
  x: number,
  y: number,
  ctx: PaintContext,
  col?: PaintColumn,
): void {
  switch (block.kind) {
    case "paragraph":
      paintParagraph(tree, block, x, y, ctx, col);
      return;
    // Only paragraphs can carry drawings; the behind pass therefore skips
    // every other block so nothing paints twice.
    case "table":
    case "placeholder":
    case "pageBreak":
      if (ctx.layer === "behind") return;
      if (block.kind === "table") paintTable(tree, block, x, y, ctx);
      else if (block.kind === "placeholder") paintPlaceholder(tree, block, x, y);
      else if (ctx.showMarks)
        paintBreakRow(tree, block, x, y, col?.width ?? ctx.flow.contentWidthPx, ctx);
      return;
    case "group":
      for (const child of block.children) {
        paintBlock(tree, child.block, x, y + child.yPx, ctx, col);
      }
      return;
  }
}

function paintPlaceholder(
  tree: IGroup,
  block: { heightPx: number; label?: string },
  x: number,
  y: number,
): void {
  const width = 240;
  const height = Math.max(20, block.heightPx);
  tree.add(
    new Rect({
      x,
      y,
      width,
      height,
      fill: "#fafafa",
      stroke: "#d0d0d0",
      strokeWidth: 1,
      dashPattern: [4, 3],
    }),
  );
  if (block.label) {
    tree.add(
      new Text({
        x: x + 8,
        y: y + 4,
        text: `${block.label} (not rendered yet)`,
        fill: "#9a9a9a",
        fontFamily: "Inter, sans-serif",
        fontSize: 11,
      }),
    );
  }
}
