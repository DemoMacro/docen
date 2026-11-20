import { describe, expect, it } from "vitest";

import { logicalScrollOffset, physicalScrollOffset } from "./scroll";

describe("workbook scroll mapping", () => {
  it("maps a bounded browser scroll track across the full worksheet", () => {
    const logicalHeight = 20_971_520;
    const logicalViewport = 600;
    const physicalHeight = 8_000_000;
    const physicalViewport = 600;

    expect(
      logicalScrollOffset(
        physicalHeight - physicalViewport,
        physicalHeight,
        physicalViewport,
        logicalHeight,
        logicalViewport,
      ),
    ).toBe(logicalHeight - logicalViewport);
    expect(
      physicalScrollOffset(
        logicalHeight - logicalViewport,
        physicalHeight,
        physicalViewport,
        logicalHeight,
        logicalViewport,
      ),
    ).toBe(physicalHeight - physicalViewport);
  });

  it("maps the horizontal scroll track across all worksheet columns", () => {
    const logicalWidth = 16_384 * 64 + 42;
    const logicalViewport = 1_200;
    const physicalWidth = logicalWidth;
    const physicalViewport = 1_200;

    expect(
      logicalScrollOffset(
        physicalWidth - physicalViewport,
        physicalWidth,
        physicalViewport,
        logicalWidth,
        logicalViewport,
      ),
    ).toBe(logicalWidth - logicalViewport);
    expect(
      physicalScrollOffset(
        logicalWidth - logicalViewport,
        physicalWidth,
        physicalViewport,
        logicalWidth,
        logicalViewport,
      ),
    ).toBe(physicalWidth - physicalViewport);
  });

  it("keeps ordinary-size worksheets at a one-to-one scroll scale", () => {
    expect(logicalScrollOffset(250, 1_000, 400, 1_000, 400)).toBe(250);
    expect(physicalScrollOffset(250, 1_000, 400, 1_000, 400)).toBe(250);
  });
});
