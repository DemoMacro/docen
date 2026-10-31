import * as fs from "node:fs";

export interface StructuredTextLine {
  page: number;
  text: string;
  left: number;
  top: number;
  width: number;
  height: number;
  source?: "table" | "drawing";
  script?: boolean;
  marker?: boolean;
  /** The extractor's raw baseline bucket. Projection-only metadata; visual
   *  coalescing consumes it and strips it from the comparable line. */
  bucketKey?: number;
}

export interface StructuredPdf {
  pageCount: number;
  pages: { page: number; width: number; height: number }[];
  lines: StructuredTextLine[];
}

export async function readStructuredPdf(pdfPath: string): Promise<StructuredPdf> {
  const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const pdf = await getDocument({
    data: new Uint8Array(fs.readFileSync(pdfPath)),
    isEvalSupported: false,
    useSystemFonts: false,
  }).promise;
  const pages: StructuredPdf["pages"] = [];
  const lines: StructuredTextLine[] = [];

  for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
    const page = await pdf.getPage(pageNumber);
    const viewport = page.getViewport({ scale: 1 });
    const content = await page.getTextContent();
    const buckets = new Map<
      number,
      {
        text: { text: string; left: number }[];
        left: number;
        right: number;
        top: number;
        bottom: number;
      }
    >();

    for (const item of content.items) {
      if (!("str" in item) || item.str.trim() === "") continue;
      const height = Math.hypot(item.transform[2]!, item.transform[3]!);
      const top = viewport.height - item.transform[5]! - item.height;
      const left = item.transform[4]!;
      const right = left + item.width;
      const bottom = top + Math.max(item.height, height);
      const key = Math.round(top / Math.max(2, height * 0.6));
      const bucket = buckets.get(key);
      if (bucket) {
        bucket.text.push({ text: item.str, left });
        bucket.left = Math.min(bucket.left, left);
        bucket.right = Math.max(bucket.right, right);
        bucket.top = Math.min(bucket.top, top);
        bucket.bottom = Math.max(bucket.bottom, bottom);
      } else {
        buckets.set(key, {
          text: [{ text: item.str, left }],
          left,
          right,
          top,
          bottom,
        });
      }
    }

    pages.push({
      page: pageNumber,
      width: viewport.width,
      height: viewport.height,
    });
    for (const bucket of [...buckets.values()].sort((left, right) => left.top - right.top)) {
      lines.push({
        page: pageNumber,
        text: bucket.text
          .sort((left, right) => left.left - right.left)
          .map((item) => item.text)
          .join(" ")
          .replace(/\s+/g, " ")
          .trim(),
        left: bucket.left / viewport.width,
        top: bucket.top / viewport.height,
        width: (bucket.right - bucket.left) / viewport.width,
        height: (bucket.bottom - bucket.top) / viewport.height,
      });
    }
    page.cleanup();
  }
  await pdf.destroy();
  return { pageCount: pdf.numPages, pages, lines };
}
