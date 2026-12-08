import { readFile, writeFile, mkdir } from "node:fs/promises";
import { createServer, type Server } from "node:http";
import { dirname, extname, join, normalize, resolve } from "node:path";

import puppeteer, { type Browser, type Page } from "puppeteer-core";

import { browserOfficeOpenSource } from "../browser-office-open";
import { cacheFingerprint } from "./cache";
import type { StructuredPdf } from "./pdf";
import { coalesceVisualLines } from "./visual-lines";

export interface ProjectionInput {
  path: string;
  format: "docx" | "pptx";
  bytes: Uint8Array;
}

const PROJECTION_CACHE_VERSION = { docx: "78", pptx: "86" };

export function projectionFingerprint(
  format: ProjectionInput["format"],
  bytes: Uint8Array,
): string {
  return cacheFingerprint(`projection-v${PROJECTION_CACHE_VERSION[format]}`, [format, bytes]);
}

declare global {
  interface Window {
    __DOCEN_INPUT__?: {
      format: ProjectionInput["format"];
      base64: string;
    };
    __DOCEN_FEATURES__?: StructuredPdf;
    __DOCEN_ERROR__?: string;
  }
}

const COMMON_CHROME_PATHS = [
  process.env.DOCEN_CHROME,
  "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
  "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
  "C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe",
].filter((path): path is string => typeof path === "string" && path !== "");

const MIME_TYPES: Record<string, string> = {
  ".css": "text/css",
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript",
  ".json": "application/json",
  ".mjs": "text/javascript",
  ".svg": "image/svg+xml",
  ".ttf": "font/ttf",
  ".woff": "font/woff",
  ".woff2": "font/woff2",
};

const IMPORT_MAP = {
  imports: {
    "@noble/hashes/legacy.js": "/node_modules/@noble/hashes/legacy.js",
    "@noble/hashes/sha2.js": "/node_modules/@noble/hashes/sha2.js",
    "@noble/hashes/utils.js": "/node_modules/@noble/hashes/utils.js",
    "@docen/core": "/node_modules/@docen/core/dist/index.mjs",
    "@docen/core/geometry": "/node_modules/@docen/core/dist/geometry/index.mjs",
    "@docen/core/paint": "/node_modules/@docen/core/dist/paint/index.mjs",
    "@docen/core/paint/chart": "/node_modules/@docen/core/dist/paint/chart.mjs",
    "@docen/docx/layout": "/node_modules/@docen/docx/dist/layout/index.mjs",
    "@docen/editor/field-resolve": "/node_modules/@docen/editor/dist/document/field-resolve.mjs",
    "@docen/docx/core": "/node_modules/@docen/docx/dist/core.mjs",
    "@docen/layout": "/node_modules/@docen/layout/dist/index.mjs",
    "@docen/pretext": "/node_modules/@docen/pretext/dist/layout.mjs",
    "@docen/pretext/rich-inline": "/node_modules/@docen/pretext/dist/rich-inline.mjs",
    "@docen/pptx": "/node_modules/@docen/pptx/dist/index.mjs",
    "@office-open/core": "/node_modules/@office-open/core/dist/index.mjs",
    "@office-open/core/cfb": "/node_modules/@office-open/core/dist/cfb/index.mjs",
    "@office-open/core/chart": "/node_modules/@office-open/core/dist/chart/index.mjs",
    "@office-open/core/descriptor": "/node_modules/@office-open/core/dist/descriptor/index.mjs",
    "@office-open/core/drawing": "/node_modules/@office-open/core/dist/drawing/index.mjs",
    "@office-open/core/opc": "/node_modules/@office-open/core/dist/opc/index.mjs",
    "@office-open/core/patch": "/node_modules/@office-open/core/dist/patch/index.mjs",
    "@office-open/core/smartart": "/node_modules/@office-open/core/dist/smartart/index.mjs",
    "@office-open/core/vector": "/node_modules/@office-open/core/dist/vector/index.mjs",
    "@office-open/core/theme": "/node_modules/@office-open/core/dist/theme/index.mjs",
    "@office-open/core/util": "/node_modules/@office-open/core/dist/util/index.mjs",
    "@office-open/xml": "/packages/pptx/node_modules/@office-open/xml/dist/index.mjs",
    fflate: "/node_modules/fflate/esm/browser.js",
    "@office-open/docx": "/node_modules/@office-open/docx/dist/index.mjs",
    "@office-open/pptx": "/node_modules/@office-open/pptx/dist/index.mjs",
    "leafer-ui": "/node_modules/leafer-ui/dist/web.esm.min.js",
    "@leafer/core": "/node_modules/@leafer/core/lib/core.esm.min.js",
    "@leafer-ui/core": "/node_modules/@leafer-ui/core/lib/core.esm.min.js",
    "@leafer-ui/draw": "/node_modules/@leafer-ui/draw/lib/draw.esm.min.js",
    "leafer-x-metafile": "/node_modules/leafer-x-metafile/dist/index.mjs",
  },
};

const HARNESS_HTML = `<!doctype html>
<html>
<head>
  <meta charset="utf-8">
  <link rel="icon" href="data:,">
  <script type="importmap">${JSON.stringify(IMPORT_MAP)}</script>
</head>
<body>
<script type="module">
function bytesOf(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

function pushLine(output, page, left, top, width, height, text, source, script, bucketKey, rowKey, columnKey) {
  const clean = text.replace(/\\uF0B7/g, "•").replace(/\\s+/g, " ").trim();
  if (!clean || width <= 0 || height <= 0) return;
  output.lines.push({
    page,
    left,
    top,
    width,
    height,
    text: clean,
    ...(source ? { source } : {}),
    ...(script ? { script } : {}),
    ...(bucketKey == null ? {} : { bucketKey }),
    ...(rowKey == null ? {} : { rowKey }),
    ...(columnKey == null ? {} : { columnKey }),
    ...(output.textBoxKey == null ? {} : { textBoxKey: output.textBoxKey }),
  });
}

function pushMarker(
  output,
  page,
  left,
  top,
  width,
  height,
  text,
  markerKind,
) {
  const clean = text.replace(/s+/g, " ").trim();
  if (!clean || width <= 0 || height <= 0) return;
  output.lines.push({
    page,
    left,
    top,
    width,
    height,
    text: clean,
    marker: true,
    markerKind,
    ...(output.textBoxKey == null ? {} : { textBoxKey: output.textBoxKey }),
  });
}

function pushGraphic(output, page, kind, left, top, width, height) {
  if (width <= 0 || height <= 0) return;
  output.graphics.push({ page, kind, left, top, width, height });
}

function collectSlideGraphic(output, page, member, slideWidth, slideHeight) {
  let kind;
  if (member.kind === "picture" && member.src) kind = "image";
  else if ((member.kind === "shape" || member.kind === "path" || member.kind === "textBox") &&
      (member.fill || member.line)) kind = "shape";
  else return;
  const radians = (member.rotation ?? 0) * Math.PI / 180;
  const cos = Math.abs(Math.cos(radians));
  const sin = Math.abs(Math.sin(radians));
  const width = member.width * cos + member.height * sin;
  const height = member.width * sin + member.height * cos;
  pushGraphic(
    output,
    page,
    kind,
    (member.x + (member.width - width) / 2) / slideWidth,
    (member.y + (member.height - height) / 2) / slideHeight,
    width / slideWidth,
    height / slideHeight,
  );
}

function inlineSegments(items, size) {
  const segments = [];
  let current = [];
  for (const item of items) {
    const previous = current.at(-1);
    if (previous) {
      const gap = item.xPx - (previous.xPx + previous.widthPx);
      const baseline = Math.abs((item.yPx ?? 0) - (previous.yPx ?? 0));
      const script = item.style?.verticalAlign;
      const previousScript = previous.style?.verticalAlign;
      if (gap > size * 2.5 || baseline > size * 0.2 || script !== previousScript) {
        segments.push(current);
        current = [];
      }
    }
    current.push(item);
  }
  if (current.length) segments.push(current);
  return segments;
}

function collectLaidStack(
  stack,
  output,
  page,
  width,
  height,
  originX,
  originY,
  fields,
  measurer,
  source,
  bucketKey,
  rowKey,
  columnKey,
) {
  const pending = [];
  for (let index = stack.length - 1; index >= 0; index--) {
    const item = stack[index];
    pending.push({
      block: item.block,
      output,
      page,
      width,
      height,
      originX: originX + (item.xPx ?? 0),
      originY: originY + item.yPx,
      fields,
      measurer,
      source,
      bucketKey,
      rowKey,
      columnKey,
    });
  }
  while (pending.length > 0) {
    const task = pending.pop();
    collectLaidBlock(
      task.block,
      task.output,
      task.page,
      task.width,
      task.height,
      task.originX,
      task.originY,
      task.fields,
      task.measurer,
      task.source,
      task.bucketKey,
      task.rowKey,
      task.columnKey,
      pending,
    );
  }
}

function collectInlineDrawingText(
  line,
  inlineItems,
  output,
  page,
  width,
  height,
  originX,
  originY,
  indent,
  layout,
  measurer,
) {
  for (const item of line.items) {
    const source = inlineItems?.[item.inlineIndex ?? -1];
    if (item.kind !== "picture" || !Array.isArray(source?.members)) continue;
    item.members = source.members;
    for (const member of item.members) {
      if (member.kind === "smartArt") {
        const baselineDepth = layout.lineBaselineDepthPx(line, line.textEmPx ?? line.naturalPx);
        collectSmartArtPaint(
          output, page, width, height, member,
          originX + indent + item.xPx,
          originY + line.yPx + baselineDepth - item.heightPx,
          source, item.widthPx, item.heightPx,
        );
        continue;
      }
      if (member.kind !== "textBox") continue;
      const stack = layout.stackBlocks(
        member.blocks,
        member.nowrap ? Number.POSITIVE_INFINITY : member.width,
        undefined,
        measurer,
      );
      collectLaidStack(
        stack.stack,
        output,
        page,
        width,
        height,
        originX + indent + (item.xPx ?? 0) + member.x,
        originY + line.yPx + (item.yPx ?? 0) + member.y,
        undefined,
        measurer,
        "metafile",
      );
    }
  }
}

function collectLaidBlock(
  block,
  output,
  page,
  width,
  height,
  originX,
  originY,
  fields,
  measurer,
  source,
  bucketKey,
  rowKey,
  columnKey,
  pending = [],
) {
  if (block.kind === "pageBreak") {
    pushMarker(
      output,
      page,
      originX / width,
      (originY + block.heightPx * 0.8) / height,
      0.12,
      20 / height,
      block.label === "columnBreak" ? "column break" : "page break",
      "break",
    );
    return;
  }
  if (block.kind === "paragraph") {
    for (const line of block.lines) {
      const indent = (block.indent?.leftPx ?? 0) +
        (line.firstLineIndentPx ?? 0) +
        (line.xOffsetPx ?? 0);
      collectInlineDrawingText(
        line,
        block.inline,
        output,
        page,
        width,
        height,
        originX,
        originY,
        indent,
        globalThis.__DOCEN_LAYOUT__,
        measurer,
      );
      const baselineDepth = globalThis.__DOCEN_LAYOUT__.lineBaselineDepthPx(
        line,
        line.textEmPx ?? line.naturalPx,
      );
      for (const item of line.items) {
        if (item.kind !== "picture" || item.members?.some((member) => member.kind === "smartArt"))
          continue;
        pushGraphic(
          output,
          page,
          "image",
          (originX + indent + item.xPx) / width,
          (originY + line.yPx + baselineDepth - item.heightPx) / height,
          item.widthPx / width,
          item.heightPx / height,
        );
      }
    const textItems = line.items.flatMap((item) => {
      if (item.kind === "tab" && item.leader) {
        return [{
          kind: "text",
          inlineIndex: item.inlineIndex,
          xPx: item.xPx,
          widthPx: item.widthPx,
          text: " ".repeat(Math.max(1, Math.round(item.widthPx / 8))),
        }];
      }
      if (item.kind !== "text") return [];
      return [{
        ...item,
        style: block.inline?.[item.inlineIndex]?.style,
        field: block.inline?.[item.inlineIndex]?.field,
        resolved: block.inline?.[item.inlineIndex]?.resolved,
        resolvedByPage: block.inline?.[item.inlineIndex]?.resolvedByPage,
      }];
    });
      if (textItems.length === 0) continue;
      for (const marker of textItems.filter((item) => item.synthetic)) {
        const markerSize = marker.style?.sizePx ?? line.textEmPx ?? line.naturalPx;
        pushMarker(
          output,
          page,
          (originX + indent + marker.xPx) / width,
          (originY + line.yPx +
            (line.baselinePadPx ?? markerSize * 0.85) - markerSize) / height,
          marker.widthPx * 0.55 / width,
          markerSize / height,
          marker.text,
          "bullet",
        );
      }
      const bodyTextItems = textItems.filter((item) => !item.synthetic);
      if (bodyTextItems.length === 0) continue;
      const lineLeft = Math.min(...bodyTextItems.map((item) => originX + indent + item.xPx));
      const right = Math.max(
        ...bodyTextItems.map((item) => originX + indent + item.xPx + item.widthPx),
      );
      const size = Math.max(
        ...bodyTextItems.map((item) => item.style?.sizePx ?? line.textEmPx ?? line.naturalPx),
      );
      const normalSize = Math.max(
        ...bodyTextItems.map((item) => item.style?.sizePx ?? line.textEmPx ?? line.naturalPx),
      );
      for (const segment of inlineSegments(bodyTextItems, size)) {
        const segmentLeft = Math.min(...segment.map((item) => originX + indent + item.xPx));
        const segmentRight = Math.max(
          ...segment.map((item) => originX + indent + item.xPx + item.widthPx),
        );
        const script = segment[0]?.style?.verticalAlign;
        const scriptSize = Math.max(...segment.map((item) =>
          item.style?.verticalAlign ? (item.style?.sizePx ?? size) * 0.65 : item.style?.sizePx ?? size
        ));
        const scriptOffset = script === "superscript"
          ? (normalSize - scriptSize) * 0.85 - normalSize * 0.34
          : script === "subscript"
            ? (normalSize - scriptSize) * 0.85 + normalSize * 0.17
            : 0;
        pushLine(
          output,
          page,
          segmentLeft / width,
          (originY + line.yPx + (line.baselinePadPx ?? size * 0.85) - size + scriptOffset) /
            height,
          (segmentRight - segmentLeft) / width,
          size / height,
          segment.map((item) => item.field === "page"
            ? fields?.pageNumber ?? "0"
            : item.field === "numPages"
              ? fields?.pageCount ?? "0"
              : item.resolvedByPage?.get(page - 1) ?? item.resolved ?? item.text).join(""),
          source,
          script !== undefined,
          bucketKey ?? Math.round(
            (originY + line.yPx + (line.baselinePadPx ?? size * 0.85)) * 4,
          ),
          rowKey,
          columnKey,
        );
      }
    }
    for (const drawing of block.drawings ?? []) {
      const drawingPin = drawing.pinned ?? {
        x: drawing.anchor.horizontal.align === "center"
          ? (width - drawing.width) / 2
          : drawing.anchor.horizontal.align === "right"
            ? width - drawing.width
            : originX + (drawing.anchor.horizontal.offsetPx ?? 0),
        y: drawing.anchor.vertical.align === "center"
          ? (height - drawing.height) / 2
          : drawing.anchor.vertical.align === "bottom"
            ? height - drawing.height
            : originY + (drawing.anchor.vertical.offsetPx ?? 0),
      };
      pushGraphic(
        output,
        page,
        drawing.kind === "picture" ? "image" : "shape",
        drawingPin.x / width,
        drawingPin.y / height,
        drawing.width / width,
        drawing.height / height,
      );
      collectDrawingText(
        drawing,
        output,
        page,
        width,
        height,
        originX,
        originY,
        fields,
        measurer,
        source,
      );
    }
    return;
  }
  if (block.kind === "table") {
    const colX = [0];
    const rowY = [0];
    for (const value of block.columnWidthsPx) colX.push(colX.at(-1) + value);
    const columnCount = block.columnWidthsPx.length;
    for (const row of block.rows) rowY.push(rowY.at(-1) + row.heightPx);
    const occupied = block.rows.map(() => []);
    const cellTasks = [];
    block.rows.forEach((row, rowIndex) => {
      let col = 0;
      for (const cell of row.cells) {
        while (col < columnCount && occupied[rowIndex][col]) col++;
        if (col >= columnCount) break;
        const colspan = Math.min(cell.colspan, columnCount - col);
        const rowspan = Math.min(cell.rowspan ?? 1, block.rows.length - rowIndex);
        for (let dy = 0; dy < rowspan; dy++) {
          for (let dx = 0; dx < colspan; dx++) occupied[rowIndex + dy][col + dx] = true;
        }
        const cellX = originX + colX[col] + (cell.insets?.left ?? 0);
        const cellY = originY + rowY[rowIndex] + (cell.insets?.top ?? 0) +
          (cell.contentOffsetYPx ?? 0);
        for (let itemIndex = 0; itemIndex < cell.stack.length; itemIndex++) {
          const item = cell.stack[itemIndex];
          cellTasks.push({
            block: item.block,
            output,
            page,
            width,
            height,
            originX: cellX + (item.xPx ?? 0),
            originY: cellY + item.yPx,
            fields,
            measurer,
            source: "table",
            bucketKey: Math.round((cellX * 8 + cellY) * 4),
            rowKey: rowIndex,
            columnKey,
          });
        }
        col += colspan;
      }
    });
    for (let index = cellTasks.length - 1; index >= 0; index--) {
      pending.push(cellTasks[index]);
    }
    return;
  }
  if (block.kind === "group") {
    for (let index = block.children.length - 1; index >= 0; index--) {
      const item = block.children[index];
      pending.push({
        block: item.block,
        output,
        page,
        width,
        height,
        originX: originX + (item.xPx ?? 0),
        originY: originY + item.yPx,
        fields,
        measurer,
        source,
        bucketKey,
        rowKey,
        columnKey,
      });
    }
  }
}

function collectVerticalTextBox(
  member,
  output,
  page,
  projectedWidth,
  projectedHeight,
  measurer,
  source,
) {
  if (member.textVertical !== "vertical" && member.textVertical !== "vertical270") return;
  const contentWidth = member.height -
    (member.insets?.top ?? 0) - (member.insets?.bottom ?? 0);
  const stack = globalThis.__DOCEN_LAYOUT__.stackBlocks(
    member.blocks,
    contentWidth,
    undefined,
    measurer,
  );

  for (const item of stack.stack) {
    const block = item.block;
    if (block.kind !== "paragraph") continue;
    for (const line of block.lines) {
      const indent = (block.indent?.leftPx ?? 0) +
        (line.firstLineIndentPx ?? 0) + (line.xOffsetPx ?? 0);
      const textItems = line.items
        .filter((lineItem) => lineItem.kind === "text")
        .map((lineItem) => ({
          ...lineItem,
          style: block.inline?.[lineItem.inlineIndex]?.style,
        }));
      if (textItems.length === 0) continue;
      const size = Math.max(
        ...textItems.map((lineItem) => lineItem.style?.sizePx ?? line.textEmPx ?? line.naturalPx),
      );
      const depth = item.yPx + line.yPx +
        (globalThis.__DOCEN_LAYOUT__?.lineBaselineDepthPx?.(line, size) ??
          line.baselinePadPx ?? size * 0.85);

      for (const segment of inlineSegments(textItems, size)) {
        const segmentLeft = Math.min(...segment.map((lineItem) => lineItem.xPx));
        const segmentRight = Math.max(
          ...segment.map((lineItem) => lineItem.xPx + lineItem.widthPx),
        );
        const origin = globalThis.__DOCEN_LAYOUT__.textBoxBaselineOrigin(
          member,
          depth,
          indent + segmentLeft,
          stack.heightPx,
        );
        const text = segment.map((lineItem) => lineItem.text).join(" ");
        pushLine(
          output,
          page,
          origin.x / projectedWidth,
          (origin.y - size) / projectedHeight,
          (segmentRight - segmentLeft) / projectedWidth,
          size / projectedHeight,
          text,
          source,
        );
      }
    }
  }
}

function collectDrawingText(
  drawing,
  output,
  page,
  width,
  height,
  originX,
  originY,
  fields,
  measurer,
  source,
) {
  const pin = drawing.pinned ?? {
    x: drawing.anchor.horizontal.align === "center"
      ? (width - drawing.width) / 2
      : drawing.anchor.horizontal.align === "right"
        ? width - drawing.width
        : originX + (drawing.anchor.horizontal.offsetPx ?? 0),
    y: drawing.anchor.vertical.align === "center"
      ? (height - drawing.height) / 2
      : drawing.anchor.vertical.align === "bottom"
        ? height - drawing.height
        : originY + (drawing.anchor.vertical.offsetPx ?? 0),
  };
  const left = pin.x;
  const top = pin.y;

  for (const member of drawing.members) {
    if (member.kind === "smartArt") {
      collectSmartArtPaint(output, page, width, height, member, left, top, drawing, drawing.width, drawing.height);
      continue;
    }
    if (member.kind !== "textBox") continue;
    if (member.textVertical) {
      const verticalMember = member.autoFit
        ? {
            ...member,
            height: globalThis.__DOCEN_LAYOUT__.verticalAutoFitHeightPx(
              member.blocks,
              member.height,
              member.insets,
              measurer,
            ),
          }
        : member;
      let projectedMember = verticalMember;
      if (verticalMember !== member) {
        const fitted = globalThis.__DOCEN_LAYOUT__.stackBlocks(
          verticalMember.blocks,
          Math.max(
            0,
            verticalMember.height -
              (verticalMember.insets?.top ?? 0) -
              (verticalMember.insets?.bottom ?? 0),
          ),
          undefined,
          measurer,
        );
        projectedMember = {
          ...verticalMember,
          width:
            (verticalMember.insets?.left ?? 0) +
            fitted.heightPx +
            (verticalMember.insets?.right ?? 0),
        };
      }
      collectVerticalTextBox(
        {
          ...projectedMember,
          x: left + (member.x ?? 0),
          y: top + (member.y ?? 0),
        },
        output,
        page,
        width,
        height,
        measurer,
          "drawing",
      );
      continue;
    }
    const boxLeft = left + (member.x ?? 0) + (member.insets?.left ?? 0);
    let boxTop = top + (member.y ?? 0) + (member.insets?.top ?? 0);
    let effectiveMember = member.textVertical && member.autoFit
      ? {
          ...member,
          height: globalThis.__DOCEN_LAYOUT__.verticalAutoFitHeightPx(
            member.blocks,
            member.height,
            member.insets,
            measurer,
          ),
        }
      : member;
    if (effectiveMember !== member) {
      const fitted = globalThis.__DOCEN_LAYOUT__.stackBlocks(
        effectiveMember.blocks,
        Math.max(
          0,
          effectiveMember.height -
            (effectiveMember.insets?.top ?? 0) -
            (effectiveMember.insets?.bottom ?? 0),
        ),
        undefined,
        measurer,
      );
      effectiveMember = {
        ...effectiveMember,
        width:
          (effectiveMember.insets?.left ?? 0) +
          fitted.heightPx +
          (effectiveMember.insets?.right ?? 0),
      };
    }
    const contentWidth = effectiveMember.nowrap
      ? Number.POSITIVE_INFINITY
      : effectiveMember.width -
      (member.insets?.left ?? 0) -
      (member.insets?.right ?? 0);
    const stack = globalThis.__DOCEN_LAYOUT__.stackBlocks(
      effectiveMember.blocks,
      contentWidth,
      undefined,
      measurer,
    );
    if (member.anchor === "center" || member.anchor === "bottom") {
      const boxHeight = member.autoFit
        ? (member.insets?.top ?? 0) + stack.heightPx + (member.insets?.bottom ?? 0)
        : member.height;
      const slack = Math.max(0, boxHeight -
        (member.insets?.top ?? 0) - (member.insets?.bottom ?? 0) - stack.heightPx);
      boxTop += member.anchor === "center" ? slack / 2 : slack;
    }
    collectLaidStack(
      stack.stack,
      output,
      page,
      width,
      height,
      left + (effectiveMember.x ?? 0) + (effectiveMember.insets?.left ?? 0),
      boxTop,
      fields,
      measurer,
      "drawing",
    );
  }
}

function layoutFurnitureSections(sections, layout, measurer) {
  return sections.map((section) => {
    const furniture = section.furniture;
    if (!furniture) return undefined;
    const lay = (blocks) => {
      if (!blocks) return undefined;
      const laid = layout.stackBlocks(blocks, section.flow.contentWidthPx, undefined, measurer);
      return { stack: laid.stack, heightPx: laid.heightPx };
    };
    return {
      header: [furniture.header, furniture.firstHeader, furniture.evenHeader].map(lay),
      footer: [furniture.footer, furniture.firstFooter, furniture.evenFooter].map(lay),
    };
  });
}

function furnitureInset(flow, furniture, laid, slot) {
  const topMargin = flow.contentTopPx;
  const bottomMargin = flow.pageHeightPx - flow.contentTopPx - flow.contentHeightPx;
  const headerDistance = furniture.headerDistancePx ?? 48;
  const footerDistance = furniture.footerDistancePx ?? 48;
  const height = (kind) => laid?.[kind][slot]?.heightPx;
  const top = Math.max(0, headerDistance + (height("header") ?? 0) - topMargin);
  const bottom = Math.max(0, footerDistance + (height("footer") ?? 0) - bottomMargin);
  return top > 0 || bottom > 0
    ? { topPx: Math.round(top), bottomPx: Math.round(bottom) }
    : undefined;
}

function furnitureSlot(page, furniture) {
  if (furniture.titlePage && page === 0) return 1;
  if (furniture.evenAndOddHeaders && page % 2 === 1) return 2;
  return 0;
}

function collectPaintedContent(Bounds, tree, output, page, width, height, member) {
  const source = member.kind === "smartArt" || member.kind === "chart" ? "label" : undefined;
  function visit(node) {
    if (node.visible === false || node.opacity === 0) return;
    if (node.tag === "Text") {
      const rows = node.textDrawData.rows;
      const transform = node.getTransform("world");
      const size = node.fontSize;
      for (const row of rows) {
        if (row.x == null || row.y == null || !row.width) continue;
        const text = row.text ?? row.data?.map((item) => item.char ?? "").join("") ?? "";
        const bounds = new Bounds(row.x, row.y - size, row.width, size).toOuterOf(transform);
        pushLine(output, page, bounds.x / width, bounds.y / height,
          bounds.width / width, bounds.height / height, text, source);
      }
    } else if (
      (node.fill || node.stroke) &&
      ((node.tag === "Rect" && (!node.cornerRadius || member.kind === "smartArt")) ||
        (node.tag === "Ellipse" && member.kind === "smartArt") ||
        (node.tag === "Path" && member.kind === "smartArt" && member.drawingShapes?.length) ||
        (node.tag === "Path" && node.fill && member.kind === "chart" && member.chart?.threeD === true))
    ) {
      const bounds = node.getBounds("box", "world");
      pushGraphic(output, page, "shape", bounds.x / width, bounds.y / height,
        bounds.width / width, bounds.height / height);
    }
    for (const child of node.children ?? []) visit(child);
  }
  visit(tree);
}

function collectSmartArtPaint(output, page, width, height, member, x, y, frame, extentWidth, extentHeight) {
  const { Bounds, Group, paintSmartArt } = globalThis.__DOCEN_SMART_ART__;
  const tree = new Group({ x, y });
  let parent = tree;
  if (frame.rotation) {
    const center = new Group({ x: extentWidth / 2, y: extentHeight / 2, rotation: frame.rotation });
    parent = new Group({ x: -extentWidth / 2, y: -extentHeight / 2 });
    center.add(parent);
    tree.add(center);
  }
  if (frame.flipH || frame.flipV) {
    const mirror = new Group({
      x: frame.flipH ? extentWidth : 0,
      y: frame.flipV ? extentHeight : 0,
      scaleX: frame.flipH ? -1 : 1,
      scaleY: frame.flipV ? -1 : 1,
    });
    parent.add(mirror);
    parent = mirror;
  }
  paintSmartArt(parent, member);
  collectPaintedContent(Bounds, tree, output, page, width, height, member);
  tree.destroy();
}

function furnitureInsets(section, laid) {
  const furniture = section.furniture;
  if (!furniture) return undefined;
  const slots = { default: furnitureInset(section.flow, furniture, laid, 0) };
  if (furniture.titlePage) slots.first = furnitureInset(section.flow, furniture, laid, 1);
  if (furniture.evenAndOddHeaders) slots.even = furnitureInset(section.flow, furniture, laid, 2);
  return slots.default || slots.first || slots.even ? slots : undefined;
}

function collectFurniture(
  output,
  page,
  section,
  laid,
  width,
  height,
  pageNumber,
  measurer,
) {
  if (!section.furniture || !laid) return;
  const slot = furnitureSlot(page, section.furniture);
  const flow = section.flow;
  const header = laid.header[slot] ?? laid.header[0];
  if (header) {
    collectLaidStack(
      header.stack,
      output,
      page + 1,
      width,
      height,
      flow.contentLeftPx,
      section.furniture.headerDistancePx ?? 48,
      pageNumber,
      measurer,
    );
  }
  const footer = laid.footer[slot] ?? laid.footer[0];
  if (footer) {
    collectLaidStack(
      footer.stack,
      output,
      page + 1,
      width,
      height,
      flow.contentLeftPx,
      height - (section.furniture.footerDistancePx ?? 48) - footer.heightPx,
      pageNumber,
      measurer,
    );
  }
}

async function docxFeatures(bytes) {
  const parser = await import("@office-open/docx");
  const layout = await import("@docen/layout");
  const docx = await import("@docen/docx/layout");
  const fields = await import("@docen/editor/field-resolve");
  const { paintSmartArt } = await import("@docen/core/paint");
  const { Bounds, Group } = await import("leafer-ui");
  globalThis.__DOCEN_LAYOUT__ = layout;
  globalThis.__DOCEN_SMART_ART__ = { Bounds, Group, paintSmartArt };
  const parsed = await parser.parseDocument(bytes);
  const projected = docx.projectDocument(parsed);
  const measurer = new layout.TextMeasurer(layout.browserFontMetrics);
  let laidFurniture = layoutFurnitureSections(projected.sections, layout, measurer);
  const sections = projected.sections.map((section, index) => ({
    ...section,
    furnitureLaid: laidFurniture[index],
  }));
  const flowSectionsOf = () =>
    projected.sections.map((section, index) => ({
      blocks: section.blocks,
      ...(section.type ? { type: section.type } : {}),
      opts: {
        ...section.flow,
        columns: section.columns,
        footnoteDefinitions: section.footnoteDefinitions,
        endnoteDefinitions: section.endnoteDefinitions,
        ...(furnitureInsets(section, laidFurniture[index])
          ? {
              pageInsets: {
                ...furnitureInsets(section, laidFurniture[index]),
              },
            }
          : {}),
      },
    }));
  let laid = layout.layoutFlowSections(flowSectionsOf(), measurer);
  const resolved = fields.resolvePageFieldsBounded(
    laid.pages,
    sections,
    laid.sectionOfPage,
    fields.liveFieldResolver({}, false),
    () => {
      laidFurniture = layoutFurnitureSections(projected.sections, layout, measurer);
      sections.forEach((section, index) => {
        section.furnitureLaid = laidFurniture[index];
      });
      return layout.layoutFlowSections(flowSectionsOf(), measurer);
    },
  );
  laid = resolved;
  const output = { pageCount: laid.pages.length, pages: [], lines: [], graphics: [] };
  const pageOffsets = layout.computePageNumberOffsets(sections, laid.sectionOfPage);
  const formatNumber = layout.formatNumber;
  const pageNumberValue = (page, offset) => page + (offset ?? 0);
  laid.pages.forEach((page, index) => {
    const sectionIndex = laid.sectionOfPage[index] ?? 0;
    const section = sections[sectionIndex];
    const flow = layout.flowBoxForPage(section?.flow ?? {}, index);
    const width = flow.pageWidthPx ?? 794;
    const height = flow.pageHeightPx ?? 1123;
    output.pages.push({ page: index + 1, width, height });
    const pageNumber = formatNumber(section?.pageNumbering?.format, pageNumberValue(index + 1, pageOffsets[index]));
    collectFurniture(
      output,
      index,
      section,
      laidFurniture[sectionIndex],
      width,
      height,
      { pageNumber, pageCount: output.pageCount },
      measurer,
    );
    for (const segment of page.segments ?? [undefined]) {
      const body = layout.flowBoxForSegment(flow, segment);
      const items = segment ? page.items.slice(segment.startItem, segment.endItemExclusive) : page.items;
      for (const item of items) {
        collectLaidStack(
          [item],
          output,
          index + 1,
          width,
          height,
          body.contentLeftPx ?? 0,
          body.contentTopPx ?? 0,
          { pageNumber, pageCount: output.pageCount },
          measurer,
          undefined,
          undefined,
          item.xPx == null ? undefined : Math.round(item.xPx * 4),
        );
      }
    }
    if (page.footnotes) {
      const noteFlow = layout.flowBoxForSegment(flow, page.segments?.at(-1));
      collectLaidStack(
        page.footnotes.items,
        output,
        index + 1,
        width,
        height,
        noteFlow.contentLeftPx ?? 0,
        (flow.contentTopPx ?? 0) + page.footnotes.yPx,
        { pageNumber, pageCount: output.pageCount },
        measurer,
      );
    }
  });
  return output;
}

async function pptxFeatures(bytes) {
  const parser = await import("@office-open/pptx");
  const layout = await import("@docen/layout");
  const pptx = await import("@docen/pptx");
  const corePaint = await import("@docen/core/paint");
  const core = await import("@docen/core");
  const coreChartPaint = await import("@docen/core/paint/chart");
  const { Bounds, Group } = await import("leafer-ui");
  globalThis.__DOCEN_LAYOUT__ = layout;
  const parsed = await parser.parsePresentation(bytes);
  const projected = pptx.projectPresentation(parsed);
  const output = { pageCount: projected.slides.length, pages: [], lines: [], graphics: [] };
  const measurer = new layout.TextMeasurer(layout.browserFontMetrics);
  projected.slides.forEach((slide, index) => {
    const page = index + 1;
    output.pages.push({ page, width: projected.widthPx, height: projected.heightPx });
    if (slide.background?.kind === "image" && !slide.background.tile) {
      pushGraphic(output, page, "image", 0, 0, 1, 1);
    }
    for (const [memberIndex, member] of slide.members.entries()) {
      collectSlideGraphic(output, page, member, projected.widthPx, projected.heightPx);
      if (member.kind === "smartArt" || member.kind === "table" || member.kind === "chart") {
        const tree = new Group();
        if (member.kind === "smartArt") corePaint.paintSmartArt(tree, member);
        else if (member.kind === "chart") coreChartPaint.paintChartMember(tree, member);
        else {
          core.paintFrameTable(tree, member, {
            metrics: layout.browserFontMetrics,
            flow: {},
            pageIndex: index,
            pageCount: projected.slides.length,
            layer: "body",
            rerender: () => {},
          });
        }
        collectPaintedContent(Bounds, tree, output, page, projected.widthPx, projected.heightPx,
          member);
        tree.destroy();
        continue;
      }
      if (member.kind !== "textBox") continue;
      const memberOutput = { ...output, textBoxKey: memberIndex };
      if (member.textVertical) {
        collectVerticalTextBox(
          member,
          memberOutput,
          page,
          projected.widthPx,
          projected.heightPx,
          measurer,
        );
        continue;
      }
      const left = member.x + (member.insets?.left ?? 0);
      const width = member.nowrap
        ? Number.POSITIVE_INFINITY
        : member.width - (member.insets?.left ?? 0) - (member.insets?.right ?? 0);
      const stack = layout.stackBlocks(member.blocks, width, undefined, measurer);
      let top = member.y + (member.insets?.top ?? 0);
      if (!member.textVertical && (member.anchor === "center" || member.anchor === "bottom")) {
        const boxHeight = member.autoFit
          ? (member.insets?.top ?? 0) + stack.heightPx + (member.insets?.bottom ?? 0)
          : member.height;
        const slack = Math.max(0, boxHeight -
          (member.insets?.top ?? 0) - (member.insets?.bottom ?? 0) - stack.heightPx);
        top += member.anchor === "center" ? slack / 2 : slack;
      }
      for (const item of stack.stack) {
        const block = item.block;
        if (block.kind !== "paragraph") continue;
        for (const line of block.lines) {
          const indent = (block.indent?.leftPx ?? 0) +
            (line.firstLineIndentPx ?? 0) + (line.xOffsetPx ?? 0);
          const textItems = line.items
            .filter((item) => item.kind === "text")
            .map((item) => ({ ...item, style: block.inline?.[item.inlineIndex]?.style }));
          for (const marker of textItems.filter((item) => item.synthetic)) {
            const markerSize = marker.style?.sizePx ?? line.textEmPx ?? 18;
            pushMarker(
              memberOutput,
              page,
              (left + indent + marker.xPx) / projected.widthPx,
              (top + item.yPx + line.yPx + (line.textEmPx ?? line.baselinePadPx ?? markerSize * 0.85) -
                markerSize) / projected.heightPx,
              marker.widthPx * 0.55 / projected.widthPx,
              markerSize / projected.heightPx,
              marker.text,
              "bullet",
            );
          }
          const bodyTextItems = textItems.filter((item) => !item.synthetic);
          const mathItems = line.items.filter((item) => item.kind === "math");
          if (bodyTextItems.length === 0 && mathItems.length === 0) continue;
          const lineLeft = Math.min(...bodyTextItems.map((item) => left + indent + item.xPx));
          const right = Math.max(
            ...bodyTextItems.map((item) => left + indent + item.xPx + item.widthPx),
          );
          if (textItems.length > 0) {
            const size = Math.max(
              ...textItems.map((item) => item.style?.sizePx ?? line.textEmPx ?? line.naturalPx),
            );
            for (const segment of inlineSegments(bodyTextItems, size)) {
              const script = segment[0]?.style?.verticalAlign ? true : undefined;
              const segmentLeftLocal = Math.min(...segment.map((text) => text.xPx));
              const segmentLeft = Math.min(...segment.map((text) => left + indent + text.xPx));
              const segmentRight = Math.max(
                ...segment.map((text) => left + indent + text.xPx + text.widthPx),
              );
              let lineLeft = segmentLeft;
              const baselineDepth = globalThis.__DOCEN_LAYOUT__?.lineBaselineDepthPx?.(line, size) ??
                line.baselinePadPx ?? size * 0.85;
              let lineTop = top + item.yPx + line.yPx + baselineDepth - size;
              if (member.rotation && member.rotationAbout === "center" && !script) {
                const origin = globalThis.__DOCEN_LAYOUT__.textBoxBaselineOrigin(
                  member,
                  item.yPx + line.yPx + baselineDepth,
                  indent + segmentLeftLocal,
                  stack.heightPx,
                );
                lineLeft = origin.x;
                lineTop = origin.y - size;
              }
              pushLine(
                memberOutput,
                page,
                lineLeft / projected.widthPx,
                lineTop / projected.heightPx,
                (segmentRight - segmentLeft) / projected.widthPx,
                (script ? size * 0.65 : size) / projected.heightPx,
                [...segment]
                  .sort((left, right) => left.xPx - right.xPx)
                  .map((text) => text.text)
                  .join(" "),
                "drawing",
                script,
                Math.round((lineTop + size) * 4),
              );
            }
          }
          for (const formula of mathItems) {
            for (const part of formula.parts ?? []) {
              const formulaLeft = left + indent + formula.xPx + part.xPx;
              pushLine(
                memberOutput,
                page,
                formulaLeft / projected.widthPx,
                (top + item.yPx + line.yPx + part.yPx) / projected.heightPx,
                (part.text.length * part.fontSizePx * 0.56) / projected.widthPx,
                part.fontSizePx / projected.heightPx,
                part.text,
              );
            }
          }
        }
      }
    }
  });
  return output;
}

const input = window.__DOCEN_INPUT__;
const bytes = bytesOf(input.base64);
try {
  window.__DOCEN_FEATURES__ = await (input.format === "docx"
    ? docxFeatures(bytes)
    : pptxFeatures(bytes));
} catch (error) {
  window.__DOCEN_ERROR__ = error instanceof Error
    ? error.stack ?? error.message
    : String(error);
}
</script>
</body>
</html>`;

function startStaticServer(
  root: string,
  harnessPath: string,
): Promise<{ server: Server; port: number }> {
  return new Promise((resolvePromise, rejectPromise) => {
    const server = createServer((request, response) => {
      const url = new URL(request.url ?? "/", "http://localhost");
      const pathname = normalize(decodeURIComponent(url.pathname)).replaceAll("\\", "/");
      const target = pathname === "/harness.html" ? harnessPath : join(root, pathname);
      if (!resolve(target).startsWith(resolve(root))) {
        response.writeHead(403).end();
        return;
      }
      readFile(target)
        .then((data) => {
          const extension = extname(target).toLowerCase();
          response.writeHead(200, {
            "content-type": MIME_TYPES[extension] ?? "application/octet-stream",
            "cache-control": "no-store",
          });
          const source =
            pathname.startsWith("/node_modules/@office-open/") && extension === ".mjs"
              ? browserOfficeOpenSource(data.toString("utf8"), pathname)
              : undefined;
          response.end(source ?? data);
        })
        .catch(() => response.writeHead(404).end());
    });
    server.once("error", rejectPromise);
    server.listen(0, "127.0.0.1", () => {
      const address = server.address();
      if (!address || typeof address === "string") {
        server.close();
        rejectPromise(new Error("Oracle browser server has no port"));
        return;
      }
      resolvePromise({ server, port: address.port });
    });
  });
}

export class ProjectionRunner {
  private browser: Browser;
  private readonly port: number;
  private readonly server: Server;

  private constructor(
    browser: Browser,
    server: Server,
    port: number,
    private readonly repositoryRoot: string,
  ) {
    this.browser = browser;
    this.server = server;
    this.port = port;
  }

  private async launchBrowser(): Promise<Browser> {
    const executablePath = COMMON_CHROME_PATHS.find((path) => path !== "");
    if (!executablePath) throw new Error("Chrome or Edge is required for projection capture");
    return puppeteer.launch({
      executablePath,
      headless: true,
      args: [
        "--allow-file-access-from-files",
        "--disable-background-networking",
        "--disable-dev-shm-usage",
        "--disable-gpu",
        "--disable-extensions",
        "--no-first-run",
      ],
    });
  }

  static async start(repositoryRoot: string): Promise<ProjectionRunner> {
    const executablePath = COMMON_CHROME_PATHS.find((path) => path !== "");
    if (!executablePath) throw new Error("Chrome or Edge is required for projection capture");
    const temporaryPath = join(repositoryRoot, ".temp", "oracle", "projection-harness.html");
    await mkdir(dirname(temporaryPath), { recursive: true });
    await writeFile(temporaryPath, HARNESS_HTML);
    const { server, port } = await startStaticServer(repositoryRoot, temporaryPath);
    let browser: Browser;
    try {
      browser = await puppeteer.launch({
        executablePath,
        headless: true,
        args: ["--allow-file-access-from-files", "--disable-dev-shm-usage", "--no-first-run"],
      });
    } catch (error) {
      await new Promise<void>((resolvePromise) => server.close(() => resolvePromise()));
      throw error;
    }
    return new ProjectionRunner(browser, server, port, repositoryRoot);
  }

  async read(input: ProjectionInput): Promise<StructuredPdf> {
    let page: Page | undefined;
    try {
      try {
        page = await this.browser.newPage();
      } catch (error) {
        if (this.browser.isConnected()) throw error;
        this.browser = await this.launchBrowser();
        page = await this.browser.newPage();
      }
      try {
        await page.setCacheEnabled(false);
      } catch {
        // cache setting is best-effort
      }
      page.on("console", (message) => {
        if (message.type() === "error") {
          process.stderr.write(`[oracle-browser] ${message.type()}: ${message.text()}\n`);
        }
      });
      page.on("pageerror", (error) => {
        process.stderr.write(
          `[oracle-browser] pageerror: ${error instanceof Error ? error.message : String(error)}\n`,
        );
      });
      page.on("requestfailed", (request) => {
        process.stderr.write(
          `[oracle-browser] request failed: ${request.url()} ${request.failure()?.errorText}\n`,
        );
      });
      await page.evaluateOnNewDocument(
        (value) => {
          window.__DOCEN_INPUT__ = value;
        },
        {
          format: input.format,
          base64: Buffer.from(input.bytes).toString("base64"),
        },
      );
      await page.goto(`http://127.0.0.1:${this.port}/harness.html`);
      await page.waitForFunction(
        "window.__DOCEN_FEATURES__ != null || window.__DOCEN_ERROR__ != null",
        { timeout: 60_000 },
      );
      const failure = await page.evaluate("window.__DOCEN_ERROR__");
      if (typeof failure === "string") throw new Error(failure);
      const features = (await page.evaluate("window.__DOCEN_FEATURES__")) as StructuredPdf;
      return process.env.DOCEN_ORACLE_RAW === "1" ? features : coalesceVisualLines(features);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      throw new Error(`projection error: ${input.path}: ${message}`);
    } finally {
      await page?.close().catch(() => {});
    }
  }

  async close(): Promise<void> {
    await this.browser.close();
    await new Promise<void>((resolvePromise) => this.server.close(() => resolvePromise()));
  }
}

export async function readProjectionPdf(
  input: ProjectionInput,
  repositoryRoot: string,
): Promise<StructuredPdf> {
  const runner = await ProjectionRunner.start(repositoryRoot);
  try {
    return await runner.read(input);
  } finally {
    await runner.close();
  }
}
