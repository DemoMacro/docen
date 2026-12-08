import * as fs from "node:fs";

export interface StructuredTextLine {
  page: number;
  text: string;
  left: number;
  top: number;
  width: number;
  height: number;
  source?: "table" | "drawing" | "label";
  script?: boolean;
  marker?: boolean;
  markerKind?: "break" | "bullet";
  /** Projection-only structural identity for table rows. PDF extractor lines
   *  omit it and keep the visual-overlap fallback. */
  rowKey?: number;
  /** Projection-only column identity for flowed body text. */
  columnKey?: number;
  /** Projection-only identity of a slide text box. */
  textBoxKey?: number;
  /** The extractor's raw baseline bucket. Projection-only metadata; visual
   *  coalescing consumes it and strips it from the comparable line. */
  bucketKey?: number;
  runs?: { left: number; text: string }[];
}

export interface GraphicsItem {
  page: number;
  kind: "image" | "shape";
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface StructuredPdf {
  pageCount: number;
  pages: { page: number; width: number; height: number }[];
  lines: StructuredTextLine[];
  graphics?: GraphicsItem[];
}

interface RawTextItem {
  text: string;
  left: number;
  right: number;
  top: number;
  bottom: number;
  baseline: number;
  height: number;
}

interface RawTextLine {
  text: string;
  left: number;
  right: number;
  top: number;
  bottom: number;
  runs?: { left: number; text: string }[];
}

type Matrix = [number, number, number, number, number, number];
const IDENTITY_MATRIX: Matrix = [1, 0, 0, 1, 0, 0];

function pdfMatrix(values: unknown): Matrix | undefined {
  if ((!Array.isArray(values) && !(values instanceof Float32Array)) || values.length !== 6) {
    return undefined;
  }
  if (values.some((value) => !Number.isFinite(value))) return undefined;
  return [values[0], values[1], values[2], values[3], values[4], values[5]];
}

export function multiplyMatrix(base: Matrix, next: Matrix): Matrix {
  return [
    base[0] * next[0] + base[2] * next[1],
    base[1] * next[0] + base[3] * next[1],
    base[0] * next[2] + base[2] * next[3],
    base[1] * next[2] + base[3] * next[3],
    base[0] * next[4] + base[2] * next[5] + base[4],
    base[1] * next[4] + base[3] * next[5] + base[5],
  ];
}

function applyMatrix(matrix: Matrix, x: number, y: number): [number, number] {
  return [matrix[0] * x + matrix[2] * y + matrix[4], matrix[1] * x + matrix[3] * y + matrix[5]];
}

export function transformedBounds(
  matrix: Matrix,
  x: number,
  y: number,
  width: number,
  height: number,
): { left: number; top: number; right: number; bottom: number } {
  const corners = [
    applyMatrix(matrix, x, y),
    applyMatrix(matrix, x + width, y),
    applyMatrix(matrix, x, y + height),
    applyMatrix(matrix, x + width, y + height),
  ];
  return {
    left: Math.min(...corners.map(([left]) => left)),
    top: Math.min(...corners.map(([, top]) => top)),
    right: Math.max(...corners.map(([right]) => right)),
    bottom: Math.max(...corners.map(([, bottom]) => bottom)),
  };
}

export function paintedRectangle(
  path: unknown,
  bounds: unknown,
): [number, number, number, number] | undefined {
  const moveTo = 0;
  const lineTo = 1;
  const closePath = 3;
  if (
    !(path instanceof Float32Array) ||
    path.length !== 13 ||
    path[0] !== moveTo ||
    path[3] !== lineTo ||
    path[6] !== lineTo ||
    path[9] !== lineTo ||
    path[12] !== closePath
  )
    return undefined;
  if (!(bounds instanceof Float32Array) || bounds.length !== 4) return undefined;
  const [left, top, right, bottom] = bounds;
  if (
    left === undefined ||
    top === undefined ||
    right === undefined ||
    bottom === undefined ||
    right <= left ||
    bottom <= top
  )
    return undefined;
  const vertices = new Set<number>();
  let previousX = path[10];
  let previousY = path[11];
  for (const offset of [1, 4, 7, 10]) {
    const vertexX = path[offset];
    const vertexY = path[offset + 1];
    if ((vertexX !== left && vertexX !== right) || (vertexY !== top && vertexY !== bottom))
      return undefined;
    if ((vertexX === previousX) === (vertexY === previousY)) return undefined;
    vertices.add(Number(vertexX === right) + 2 * Number(vertexY === bottom));
    previousX = vertexX;
    previousY = vertexY;
  }
  if (vertices.size !== 4) return undefined;
  return [left, top, right - left, bottom - top];
}

interface BaselineBucket extends Omit<RawTextLine, "text"> {
  text: { text: string; left: number; right: number }[];
  baselineSum: number;
  height: number;
  itemCount: number;
}

/** Cluster glyph runs by their actual baseline, not a quantized top edge. A
 *  fixed top/h bucket aliases when large and small type share a page, turning
 *  separate visual rows into one impossible interleaved line. */
export function bucketPdfTextItems(items: readonly RawTextItem[]): RawTextLine[] {
  const buckets: BaselineBucket[] = [];
  for (const item of items) {
    let bucket: BaselineBucket | undefined;
    let bestDistance = Number.POSITIVE_INFINITY;
    for (const candidate of buckets) {
      const distance = Math.abs(candidate.baselineSum / candidate.itemCount - item.baseline);
      const tolerance = Math.max(1, Math.min(candidate.height, item.height) * 0.45);
      if (distance <= tolerance && distance < bestDistance) {
        bucket = candidate;
        bestDistance = distance;
      }
    }
    if (bucket) {
      bucket.text.push({ text: item.text, left: item.left, right: item.right });
      bucket.left = Math.min(bucket.left, item.left);
      bucket.right = Math.max(bucket.right, item.right);
      bucket.top = Math.min(bucket.top, item.top);
      bucket.bottom = Math.max(bucket.bottom, item.bottom);
      bucket.baselineSum += item.baseline;
      bucket.height = Math.max(bucket.height, item.height);
      bucket.itemCount += 1;
      continue;
    }
    buckets.push({
      text: [{ text: item.text, left: item.left, right: item.right }],
      left: item.left,
      right: item.right,
      top: item.top,
      bottom: item.bottom,
      baselineSum: item.baseline,
      height: item.height,
      itemCount: 1,
    });
  }

  return buckets
    .sort(
      (left, right) =>
        left.baselineSum / left.itemCount - right.baselineSum / right.itemCount ||
        left.left - right.left,
    )
    .flatMap((bucket) => {
      const sortedRuns = bucket.text
        .sort((left, right) => left.left - right.left)
        .map((item) => ({ left: item.left, right: item.right, text: item.text }));
      const maxGap = bucket.height * 2.5;
      const segments: Array<typeof sortedRuns> = [[]];
      for (const run of sortedRuns) {
        const previous = segments.at(-1)!.at(-1);
        if (previous && run.left - previous.right > maxGap) segments.push([]);
        segments.at(-1)!.push(run);
      }
      return segments.map((runs) => ({
        text: runs
          .map((item, index) => {
            if (index === 0) return item.text;
            const previous = runs[index - 1]!;
            const gap = item.left - previous.right;
            const spaceWidth = Math.max(1, bucket.height * 0.28);
            return `${gap >= spaceWidth ? " " : ""}${item.text}`;
          })
          .join("")
          .replace(/\s+/g, " ")
          .trim(),
        left: Math.min(...runs.map((item) => item.left)),
        right: Math.max(...runs.map((item) => item.right)),
        top: bucket.top,
        bottom: bucket.bottom,
        runs: runs.map((item) => ({ left: item.left, text: item.text })),
      }));
    });
}

export async function readStructuredPdf(pdfPath: string): Promise<StructuredPdf> {
  const { getDocument, OPS } = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const pdf = await getDocument({
    data: new Uint8Array(fs.readFileSync(pdfPath)),
    isEvalSupported: false,
    useSystemFonts: false,
  }).promise;
  const pages: StructuredPdf["pages"] = [];
  const lines: StructuredTextLine[] = [];
  const graphics: GraphicsItem[] = [];

  for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
    const page = await pdf.getPage(pageNumber);
    const viewport = page.getViewport({ scale: 1 });
    const content = await page.getTextContent();
    const items: RawTextItem[] = [];
    const ops = await page.getOperatorList();
    const pageMatrix = pdfMatrix(viewport.transform) ?? IDENTITY_MATRIX;
    let state = { matrix: pageMatrix, fillAlpha: 1, strokeAlpha: 1 };
    const stack: (typeof state)[] = [];

    function addGraphic(kind: GraphicsItem["kind"], rect: [number, number, number, number]): void {
      const bounds = transformedBounds(state.matrix, ...rect);
      if (
        kind === "shape" &&
        bounds.left <= 0.01 &&
        bounds.top <= 0.01 &&
        bounds.right >= viewport.width - 0.01 &&
        bounds.bottom >= viewport.height - 0.01
      )
        return;
      graphics.push({
        page: pageNumber,
        kind,
        left: bounds.left / viewport.width,
        top: bounds.top / viewport.height,
        width: (bounds.right - bounds.left) / viewport.width,
        height: (bounds.bottom - bounds.top) / viewport.height,
      });
    }

    for (let opIndex = 0; opIndex < ops.fnArray.length; opIndex++) {
      const fn = ops.fnArray[opIndex];
      const args = ops.argsArray[opIndex];
      if (fn === OPS.save || fn === OPS.paintFormXObjectBegin) stack.push({ ...state });
      if (fn === OPS.restore || fn === OPS.paintFormXObjectEnd) {
        state = stack.pop() ?? { matrix: pageMatrix, fillAlpha: 1, strokeAlpha: 1 };
      } else if (fn === OPS.transform || fn === OPS.paintFormXObjectBegin) {
        const transform = pdfMatrix(fn === OPS.transform ? args : args?.[0]);
        if (transform) state.matrix = multiplyMatrix(state.matrix, transform);
      } else if (fn === OPS.setGState) {
        for (const [key, value] of args?.[0] ?? []) {
          if (typeof value !== "number") continue;
          if (key === "ca") state.fillAlpha = value;
          if (key === "CA") state.strokeAlpha = value;
        }
      } else if (fn === OPS.paintImageXObject || fn === OPS.paintInlineImageXObject) {
        addGraphic("image", [0, 0, 1, 1]);
      } else if (fn === OPS.constructPath && args) {
        const paint = args[0];
        const fills = paint === OPS.fill || paint === OPS.eoFill;
        const strokes = paint === OPS.stroke || paint === OPS.closeStroke;
        const fillsAndStrokes =
          paint === OPS.fillStroke ||
          paint === OPS.eoFillStroke ||
          paint === OPS.closeFillStroke ||
          paint === OPS.closeEOFillStroke;
        if (
          !((fills || fillsAndStrokes) && state.fillAlpha > 0) &&
          !((strokes || fillsAndStrokes) && state.strokeAlpha > 0)
        )
          continue;
        const rect = paintedRectangle(args[1]?.[0], args[2]);
        if (rect) addGraphic("shape", rect);
      }
    }

    for (const item of content.items) {
      if (!("str" in item) || item.str.trim() === "") continue;
      const height = Math.hypot(item.transform[2]!, item.transform[3]!);
      const baseline = viewport.height - item.transform[5]!;
      const top = baseline - item.height;
      const left = item.transform[4]!;
      const right = left + item.width;
      const bottom = top + Math.max(item.height, height);
      items.push({ text: item.str, left, right, top, bottom, baseline, height });
    }

    pages.push({
      page: pageNumber,
      width: viewport.width,
      height: viewport.height,
    });
    for (const bucket of bucketPdfTextItems(items)) {
      lines.push({
        page: pageNumber,
        left: bucket.left / viewport.width,
        text: bucket.text,
        top: bucket.top / viewport.height,
        width: (bucket.right - bucket.left) / viewport.width,
        height: (bucket.bottom - bucket.top) / viewport.height,
        ...(bucket.runs == null
          ? {}
          : {
              runs: bucket.runs.map((run) => ({
                left: run.left / viewport.width,
                text: run.text,
              })),
            }),
      });
    }
    page.cleanup();
  }
  await pdf.destroy();
  return { pageCount: pdf.numPages, pages, lines, graphics };
}
