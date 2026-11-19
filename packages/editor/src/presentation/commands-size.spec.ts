// @vitest-environment node

import { describe, expect, it } from "vitest";

import { nextSlideSizeOf } from "./commands";

describe("slide size cycling", () => {
  it("cycles the two standard sizes", () => {
    expect(nextSlideSizeOf("16:9")).toBe("4:3");
    expect(nextSlideSizeOf("4:3")).toBe("16:9");
    expect(nextSlideSizeOf(undefined)).toBe("16:9");
  });

  it("preserves custom dimensions", () => {
    const custom = { width: 10000000, height: 6000000 };
    expect(nextSlideSizeOf(custom)).toBe(custom);
  });
});
