import { describe, expect, it } from "vitest";

import { inverseRotatedDelta } from "./overlay";

describe("inverseRotatedDelta", () => {
  it("maps screen pointer motion back onto a rotated frame's local axes", () => {
    expect(inverseRotatedDelta(0, 12, 90).dx).toBeCloseTo(12);
    expect(inverseRotatedDelta(0, 12, 90).dy).toBeCloseTo(0);
    expect(inverseRotatedDelta(12, 0, 0)).toEqual({ dx: 12, dy: 0 });
  });
});
