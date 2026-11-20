import type { Box } from "../drawing/geometry";

export function toggleSelection(selected: readonly number[], child: number): number[] {
  const next = new Set(selected);
  if (next.has(child)) next.delete(child);
  else next.add(child);
  return [...next].sort((a, b) => a - b);
}

export function rangeSelection(anchor: number, child: number): number[] {
  const start = Math.min(anchor, child);
  const end = Math.max(anchor, child);
  return Array.from({ length: end - start + 1 }, (_, index) => start + index);
}

export function groupInsertionIndex(selected: readonly number[]): number {
  const highestSelected = Math.max(...selected);
  return highestSelected - selected.filter((index) => index < highestSelected).length;
}

export function unionSelectionBox(boxes: readonly Box[]): Box | null {
  if (boxes.length === 0) return null;
  const left = Math.min(...boxes.map((box) => box.x));
  const top = Math.min(...boxes.map((box) => box.y));
  const right = Math.max(...boxes.map((box) => box.x + box.width));
  const bottom = Math.max(...boxes.map((box) => box.y + box.height));
  return { x: left, y: top, width: right - left, height: bottom - top };
}

export function resizeSelectionBoxes(boxes: readonly Box[], origin: Box, target: Box): Box[] {
  const scaleX = origin.width === 0 ? 1 : target.width / origin.width;
  const scaleY = origin.height === 0 ? 1 : target.height / origin.height;
  return boxes.map((box) => ({
    x: target.x + (box.x - origin.x) * scaleX,
    y: target.y + (box.y - origin.y) * scaleY,
    width: box.width * scaleX,
    height: box.height * scaleY,
  }));
}

export function distributeSelectionBoxes(
  boxes: readonly Box[],
  axis: "horizontal" | "vertical",
): Box[] | null {
  if (boxes.length < 3) return null;
  const start = axis === "horizontal" ? "x" : "y";
  const size = axis === "horizontal" ? "width" : "height";
  const sorted = boxes
    .map((box, index) => ({ box, index }))
    .sort((a, b) => a.box[start] - b.box[start]);
  const first = sorted[0]!.box;
  const last = sorted.at(-1)!.box;
  const firstEnd = first[start] + first[size];
  const middleWidth = sorted.slice(1, -1).reduce((sum, item) => sum + item.box[size], 0);
  const gap = (last[start] - firstEnd - middleWidth) / (sorted.length - 1);
  let cursor = firstEnd;
  const result = [...boxes];
  for (const item of sorted.slice(1, -1)) {
    result[item.index] = { ...item.box, [start]: cursor + gap };
    cursor += item.box[size] + gap;
  }
  return result;
}
