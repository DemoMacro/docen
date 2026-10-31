import { describe, expect, it } from "vitest";

import type { LayoutDrawing } from "../layout-doc";
import { drawingWrapBox } from "./drawing";

const drawing = (distances: LayoutDrawing["distances"]): LayoutDrawing => ({
  anchor: {
    horizontal: { relative: "column", offsetPx: 0 },
    vertical: { relative: "paragraph", offsetPx: 0 },
  },
  width: 20,
  height: 10,
  members: [],
  wrap: "square",
  distances,
});

describe("drawingWrapBox", () => {
  it("drops a left wrap distance hidden by the column edge", () => {
    const box = drawingWrapBox(drawing({ left: 50, right: 30 }), 0, 100, false, 0);
    expect(box).toMatchObject({ x0Px: 0, widthPx: 50 });
  });

  it("keeps both wrap distances when neither edge is clipped", () => {
    const box = drawingWrapBox(drawing({ left: 10, right: 30 }), 0, 100, false, 20);
    expect(box).toMatchObject({ x0Px: 10, widthPx: 60 });
  });
});
