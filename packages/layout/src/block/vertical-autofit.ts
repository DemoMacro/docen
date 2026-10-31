import type { LayoutBlock } from "../layout-doc";
import type { TextMeasurer } from "../text/measure";
import { stackBlocks } from "./block";

/** A vertical `spAutoFit` body grows along the rotated text-flow axis (the
 *  box height): lay the content unwrapped, take its widest column length, and
 *  add the two flow-direction insets. This matches Word when a stale declared
 *  extent is shorter than the text's natural line. */
export function verticalAutoFitHeightPx(
  blocks: readonly LayoutBlock[],
  heightPx: number,
  insets: { left?: number; top?: number; right?: number; bottom?: number } | undefined,
  measurer: TextMeasurer,
): number {
  const unwrapped = stackBlocks(blocks, Number.POSITIVE_INFINITY, undefined, measurer);
  let contentPx = 0;
  for (const item of unwrapped.stack) {
    if (item.block.kind !== "paragraph") continue;
    for (const line of item.block.lines) {
      contentPx = Math.max(
        contentPx,
        ...line.items.map((lineItem) => lineItem.xPx + lineItem.widthPx),
      );
    }
  }
  return (insets?.top ?? 0) + contentPx + (insets?.bottom ?? 0) || heightPx;
}
