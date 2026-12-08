import { mkdtempSync, rmSync, rmdirSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { describe, expect, it } from "vitest";

import {
  bucketPdfTextItems,
  multiplyMatrix,
  paintedRectangle,
  readStructuredPdf,
  transformedBounds,
} from "./pdf";

const item = (text: string, left: number, baseline: number, height: number, width = 10) => ({
  text,
  left,
  right: left + width,
  top: baseline - height,
  bottom: baseline,
  baseline,
  height,
});

function rectanglePdf(): string {
  const content = [
    "q /NoStroke gs 10 10 10 10 re S 20 20 10 10 re B Q",
    "q /NoFill gs 30 30 10 10 re f 40 40 10 10 re B Q",
    "q /Invisible gs 50 50 10 10 re B Q",
    "60 60 10 10 re S",
  ].join("\n");
  const objects = [
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 100 100] /Contents 4 0 R /Resources << /ExtGState << /NoStroke << /CA 0 >> /NoFill << /ca 0 >> /Invisible << /CA 0 /ca 0 >> >> >> >>",
    `<< /Length ${content.length} >>\nstream\n${content}\nendstream`,
  ];
  let pdf = "%PDF-1.4\n";
  const offsets = objects.map((object, index) => {
    const offset = pdf.length;
    pdf += `${index + 1} 0 obj\n${object}\nendobj\n`;
    return `${String(offset).padStart(10, "0")} 00000 n \n`;
  });
  return `${pdf}xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${offsets.join("")}trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${pdf.length}\n%%EOF\n`;
}

describe("structured PDF text extraction", () => {
  it("counts rectangles with visible paint and restores fill and stroke alpha", async () => {
    const directory = mkdtempSync(join(tmpdir(), "docen-pdf-paint-"));
    try {
      const path = join(directory, "rectangles.pdf");
      writeFileSync(path, rectanglePdf());
      const { graphics } = await readStructuredPdf(path);
      expect(graphics?.map(({ kind, left }) => ({ kind, left }))).toEqual([
        { kind: "shape", left: 0.2 },
        { kind: "shape", left: 0.4 },
        { kind: "shape", left: 0.6 },
      ]);
    } finally {
      rmSync(join(directory, "rectangles.pdf"), { force: true });
      rmdirSync(directory);
    }
  });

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

  it("extracts rectangular paint paths without treating arbitrary line loops as rectangles", () => {
    const bounds = new Float32Array([10, 20, 40, 60]);
    expect(
      paintedRectangle(new Float32Array([0, 10, 20, 1, 40, 20, 1, 40, 60, 1, 10, 60, 3]), bounds),
    ).toEqual([10, 20, 30, 40]);
    expect(
      paintedRectangle(new Float32Array([0, 10, 20, 1, 40, 20, 1, 36, 60, 1, 10, 60, 3]), bounds),
    ).toBeUndefined();
    expect(
      paintedRectangle(new Float32Array([0, 10, 20, 1, 40, 60, 1, 40, 20, 1, 10, 60, 3]), bounds),
    ).toBeUndefined();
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
