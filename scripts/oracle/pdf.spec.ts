import { describe, expect, it } from "vitest";

import { bucketPdfTextItems, multiplyMatrix, transformedBounds } from "./pdf";

const item = (text: string, left: number, baseline: number, height: number, width = 10) => ({
  text,
  left,
  right: left + width,
  top: baseline - height,
  bottom: baseline,
  baseline,
  height,
});

describe("structured PDF text extraction", () => {
  it("composes PDF transforms without scaling the existing translation", () => {
    expect(multiplyMatrix([2, 0, 0, 3, 10, 20], [4, 0, 0, 5, 30, 40])).toEqual([
      8, 0, 0, 15, 70, 140,
    ]);
  });

  it("uses the transformed unit square for image bounds", () => {
    expect(transformedBounds([20, 0, 0, 10, 30, 40], 0, 0, 1, 1)).toEqual({
      left: 30,
      top: 40,
      right: 50,
      bottom: 50,
    });
  });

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

  it("does not insert spaces between adjacent glyph items", () => {
    const lines = bucketPdfTextItems([item("B", 0, 100, 10, 6), item("ook", 6.5, 100, 10, 18)]);
    expect(lines[0]?.text).toBe("Book");
  });

  it("keeps a real word gap between glyph items", () => {
    const lines = bucketPdfTextItems([
      item("Hello", 0, 100, 10, 25),
      item("world", 29, 100, 10, 25),
    ]);
    expect(lines[0]?.text).toBe("Hello world");
  });
});
