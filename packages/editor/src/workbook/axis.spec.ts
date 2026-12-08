import { describe, expect, it, vi } from "vitest";

import { createAxisMetrics, MAX_ROWS, visibleAxisIndices } from "./axis";

describe("worksheet axis metrics", () => {
  it("resolves overlapping ranges in source order", () => {
    const metrics = createAxisMetrics(10, 10, [
      { start: 3, end: 7, size: 0 },
      { start: 5, end: 5, size: 30 },
      { start: 6, end: 9, size: 15 },
    ]);

    expect([2, 3, 5, 7, 8, 10].map((index) => metrics.sizeAt(index))).toEqual([
      10, 0, 0, 0, 15, 10,
    ]);
    expect(metrics.offsetAt(8)).toBe(20);
    expect(metrics.total).toBe(60);
  });

  it("renders only visible indices across a large hidden range and a frozen axis", () => {
    const metrics = createAxisMetrics(MAX_ROWS, 20, [{ start: 3, end: 500_000, size: 0 }]);
    const start = vi.fn((index: number) => metrics.offsetAt(index));
    const size = (index: number): number => metrics.sizeAt(index);
    expect([...visibleAxisIndices(1, MAX_ROWS, start, size, 60)]).toEqual([1, 2, 500_001]);
    expect(start.mock.calls.length).toBeLessThan(40);
    expect([...visibleAxisIndices(3, 500_000, start, size)]).toEqual([]);
  });
});
