import { describe, expect, it } from "vitest";

import { hasVisibleSlideAfter, visibleSlideAt } from "./show-navigation";

const slides = [{}, { hidden: true }, {}, { hidden: true }];

describe("slide show navigation", () => {
  it("skips hidden slides in either direction within the range", () => {
    expect(visibleSlideAt(slides, 0, 3, 1, 1)).toBe(2);
    expect(visibleSlideAt(slides, 0, 3, 1, -1)).toBe(0);
  });

  it("stays inside the configured range and finds the closest visible slide", () => {
    expect(visibleSlideAt(slides, 1, 3, 3, 1)).toBe(2);
    expect(visibleSlideAt(slides, 1, 3, 1, -1)).toBe(2);
    expect(visibleSlideAt(slides, 1, 1, 1, 1)).toBeUndefined();
  });

  it("reports whether a later visible slide remains in range", () => {
    expect(hasVisibleSlideAfter(slides, 0, 3)).toBe(true);
    expect(hasVisibleSlideAfter(slides, 2, 3)).toBe(false);
  });
});
