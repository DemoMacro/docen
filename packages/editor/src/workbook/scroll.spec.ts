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

  it("keeps ordinary-size worksheets at a one-to-one scroll scale", () => {
    expect(logicalScrollOffset(250, 1_000, 400, 1_000, 400)).toBe(250);
    expect(physicalScrollOffset(250, 1_000, 400, 1_000, 400)).toBe(250);
  });
});
