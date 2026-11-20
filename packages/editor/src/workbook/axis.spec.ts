import { describe, expect, it } from "vitest";

import { createAxisMetrics } from "./axis";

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
});
