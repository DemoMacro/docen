// Block dispatch + BFC stacking. The stacker is the one vertical-margin
// model everywhere (body flow and table cells alike): a stacking context
// contains its edge margins (the first paragraph's `before` and the last
// `after` count into its height), and adjacent siblings collapse at the
// max of after/before.

import type { LayoutBlock, LayoutBlockContext, LayoutFloatZone, LayoutTable } from "../layout-doc";
import { wrapEffectsOf } from "../layout-doc";
import type { LaidOutBlock, LaidOutStackItem, LaidOutTable } from "../layout-result";
import type { TextMeasurer } from "../text/measure";
import { layoutParagraph } from "./paragraph";
import { layoutTable } from "./table";

type TableLayoutResolver = (
  table: LayoutTable,
  width: number,
  ctx: LayoutBlockContext | undefined,
  measurer: TextMeasurer,
) => LaidOutTable;

/** Lay out any block at `width` (the container's content width). */
export function layoutBlock(
  block: LayoutBlock,
  width: number,
  ctx: LayoutBlockContext | undefined,
  measurer: TextMeasurer,
): LaidOutBlock {
  return layoutBlockWithResolver(block, width, ctx, measurer);
}

function layoutBlockWithResolver(
  block: LayoutBlock,
  width: number,
  ctx: LayoutBlockContext | undefined,
  measurer: TextMeasurer,
  resolveTable?: TableLayoutResolver,
): LaidOutBlock {
  switch (block.kind) {
    case "paragraph":
      return layoutParagraph(block, width, ctx, measurer);
    case "table":
      return resolveTable
        ? resolveTable(block, width, ctx, measurer)
        : layoutTable(block, width, ctx, measurer);
    case "group": {
      const stacked = stackBlocksWithResolver(block.blocks, width, ctx, measurer, resolveTable);
      return { kind: "group", heightPx: stacked.heightPx, children: stacked.stack };
    }
    case "placeholder":
      return { kind: "placeholder", heightPx: block.heightPx, label: block.label };
    case "pageBreak":
      // The break's own row occupies a line on the page it ends (a grid pitch
      // when the section has one, a plain strut line otherwise) — Word's
      // "····分页符····" row, whose height never depends on marks visibility.
      return { kind: "pageBreak", heightPx: ctx?.linePitchPx || 20 };
    case "columnBreak":
      // A zero-height marker is committed before the column closes so paint
      // and projection can show Word's break row.
      return { kind: "pageBreak", heightPx: 0, label: "columnBreak" };
  }
}

export interface StackedBlocks {
  stack: LaidOutStackItem[];
  heightPx: number;
}

/** Stack sibling blocks vertically with collapsing paragraph margins (the
 *  cell/BFC model: edge margins count, middles collapse at the max). */
export function stackBlocks(
  blocks: readonly LayoutBlock[],
  width: number,
  ctx: LayoutBlockContext | undefined,
  measurer: TextMeasurer,
): StackedBlocks {
  return stackBlocksWithResolver(blocks, width, ctx, measurer);
}

export function stackBlocksWithResolver(
  blocks: readonly LayoutBlock[],
  width: number,
  ctx: LayoutBlockContext | undefined,
  measurer: TextMeasurer,
  resolveTable?: TableLayoutResolver,
): StackedBlocks {
  const stack: LaidOutStackItem[] = [];
  let heightPx = 0;
  let prevAfter = 0;
  let prevBlock: LayoutBlock | undefined;
  let first = true;
  // A table cell wraps its paragraphs beside cell-anchored floats (Word's
  // layoutInCell): zones accumulate cell-absolute as anchors commit, and each
  // block lays against the ones before it — the flow keeps the same list per
  // page; a cell never splits, so its list needs no page scoping.
  const cellZones: LayoutFloatZone[] | undefined = ctx?.inTable ? [] : undefined;
  for (const block of blocks) {
    // wrapPage drops with the cell: page-anchored wrap zones translate
    // through flow Y, and a cell's startY is cell-local — inside a cell only
    // paragraph/column anchors wrap (Word's layoutInCell keeps a page-anchored
    // object out of the cell's own flow).
    const blockCtx: LayoutBlockContext | undefined = cellZones
      ? { ...ctx, floatZones: cellZones, startY: heightPx, wrapPage: undefined }
      : ctx;
    const out = layoutBlockWithResolver(block, width, blockCtx, measurer, resolveTable);
    const before = out.kind === "paragraph" ? out.beforePx : 0;
    const after = out.kind === "paragraph" ? out.afterPx : 0;
    // One stack rule everywhere (body flow and table cells alike, the BFC
    // model): edge margins count, middles collapse at the max — a paragraph's
    // w:spacing belongs to its box, so the first before and last after are
    // part of the height a table row must cover.
    const contextual =
      !first &&
      block.kind === "paragraph" &&
      prevBlock?.kind === "paragraph" &&
      block.contextualSpacing === true &&
      prevBlock.contextualSpacing === true &&
      block.styleId === prevBlock.styleId;
    const gap = contextual ? 0 : first ? before : Math.max(prevAfter, before);
    heightPx += gap + out.heightPx;
    if (cellZones && out.kind === "paragraph" && out.drawings) {
      cellZones.push(...wrapEffectsOf(out.drawings, heightPx - out.heightPx, width, true).zones);
    }
    stack.push({ yPx: heightPx - out.heightPx, block: out });
    prevAfter = after;
    prevBlock = block;
    first = false;
  }
  heightPx += prevAfter; // the last paragraph's after is contained too
  return { stack, heightPx };
}
