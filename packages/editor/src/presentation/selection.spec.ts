import { describe, expect, it } from "vitest";

import {
  distributeSelectionBoxes,
  groupInsertionIndex,
  rangeSelection,
  resizeSelectionBoxes,
  toggleSelection,
  unionSelectionBox,
} from "./selection";

describe("presentation selection helpers", () => {
  it("toggles selections and expands an anchor range", () => {
    expect(toggleSelection([1, 3], 2)).toEqual([1, 2, 3]);
    expect(toggleSelection([1, 2, 3], 2)).toEqual([1, 3]);
    expect(rangeSelection(4, 1)).toEqual([1, 2, 3, 4]);
  });

  it("keeps a group at the highest selected stacking position", () => {
    expect(groupInsertionIndex([0, 2])).toBe(1);
    expect(groupInsertionIndex([1, 3])).toBe(2);
  });

  it("computes a union frame and maps boxes through a resize", () => {
    const boxes = [
      { x: 10, y: 20, width: 30, height: 20 },
      { x: 60, y: 50, width: 20, height: 10 },
    ];
    const union = unionSelectionBox(boxes)!;
    expect(union).toEqual({ x: 10, y: 20, width: 70, height: 40 });
    expect(resizeSelectionBoxes(boxes, union, { x: 20, y: 30, width: 140, height: 80 })).toEqual([
      { x: 20, y: 30, width: 60, height: 40 },
      { x: 120, y: 90, width: 40, height: 20 },
    ]);
  });

  it("distributes object boxes evenly and requires three objects", () => {
    const boxes = [
      { x: 0, y: 0, width: 10, height: 10 },
      { x: 20, y: 0, width: 10, height: 10 },
      { x: 60, y: 0, width: 10, height: 10 },
    ];
    expect(distributeSelectionBoxes(boxes, "horizontal")?.map((box) => box.x)).toEqual([0, 30, 60]);
    expect(distributeSelectionBoxes(boxes.slice(0, 2), "vertical")).toBeNull();
    expect(unionSelectionBox([])).toBeNull();
  });
});
