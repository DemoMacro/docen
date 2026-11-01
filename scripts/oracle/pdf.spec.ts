import { describe, expect, it } from "vitest";

import { bucketPdfTextItems } from "./pdf";

const item = (text: string, left: number, baseline: number, height: number) => ({
  text,
  left,
  right: left + 10,
  top: baseline - height,
  bottom: baseline,
  baseline,
  height,
});

describe("structured PDF text extraction", () => {
  it("keeps different font sizes on the same visual baseline together", () => {
    const lines = bucketPdfTextItems([item("large", 20, 100, 30), item("small", 0, 101, 14)]);
    expect(lines).toHaveLength(1);
    expect(lines[0]).toMatchObject({ text: "small large", left: 0, top: 70, bottom: 101 });
    expect(lines[0]!.runs).toEqual([
      { left: 0, text: "small" },
      { left: 20, text: "large" },
    ]);
  });

  it("separates adjacent rows that legacy top-bucket rounding aliases", () => {
    const lines = bucketPdfTextItems([item("second", 0, 116, 30), item("first", 0, 100, 14)]);
    expect(lines.map((line) => line.text)).toEqual(["first", "second"]);
    expect(lines.map((line) => line.top)).toEqual([86, 86]);
  });

  it("splits same-baseline text across large column gaps", () => {
    const lines = bucketPdfTextItems([item("left", 0, 100, 10), item("right", 100, 100, 10)]);
    expect(lines.map((line) => line.text)).toEqual(["left", "right"]);
    expect(lines.map((line) => line.left)).toEqual([0, 100]);
  });
});
