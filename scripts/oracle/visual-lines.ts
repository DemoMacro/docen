import type { StructuredPdf, StructuredTextLine } from "./pdf";

interface LineGroup {
  left: number;
  right: number;
  top: number;
  bottom: number;
  center: number;
  height: number;
  textRuns: { left: number; text: string }[];
  source?: StructuredTextLine["source"];
  script?: boolean;
  marker?: boolean;
  bucketKey?: number;
  rowKey?: number;
  columnKey?: number;
  textBoxKey?: number;
}

function extendGroup(group: LineGroup, line: StructuredTextLine): void {
  group.left = Math.min(group.left, line.left);
  group.right = Math.max(group.right, line.left + line.width);
  group.top = Math.min(group.top, line.top);
  group.bottom = Math.max(group.bottom, line.top + line.height);
  group.height = Math.max(group.height, line.height);
  group.center = Math.max(group.center, line.top + line.height / 2);
  if (line.runs) group.textRuns.push(...line.runs);
  else group.textRuns.push({ left: line.left, text: line.text });
  group.source = line.source;
  group.bucketKey = line.bucketKey;
  if (line.rowKey != null) group.rowKey = line.rowKey;
  if (line.columnKey != null) group.columnKey = line.columnKey;
}

function emit(group: LineGroup, page: number): StructuredTextLine {
  const runs = [...group.textRuns].sort((left, right) => left.left - right.left);
  return {
    page,
    left: group.left,
    top: group.top,
    width: group.right - group.left,
    height: group.height,
    text: runs
      .map((run) => run.text)
      .join(" ")
      .replace(/\s+/g, " ")
      .trim(),
    ...(group.source === "label" ? { source: group.source } : {}),
    ...(runs.length > 1 ? { runs } : {}),
    ...(group.textBoxKey == null ? {} : { textBoxKey: group.textBoxKey }),
    ...(group.script ? { script: group.script } : {}),
    ...(group.marker ? { marker: group.marker } : {}),
  };
}

export function coalesceVisualLines(input: Readonly<StructuredPdf>): StructuredPdf {
  const lines: StructuredTextLine[] = [];

  for (const pageInfo of input.pages) {
    const pageLines = input.lines
      .filter((line) => line.page === pageInfo.page)
      .sort((left, right) => left.left - right.left);
    const groups: LineGroup[] = [];

    for (const line of pageLines) {
      const height = line.height * 0.6;
      const center = line.top + line.height / 2;
      const group = groups.find((candidate) => {
        if (candidate.source === "label" || line.source === "label") return false;
        if (candidate.textBoxKey !== line.textBoxKey) return false;
        const sameBaseline =
          candidate.bucketKey !== undefined && candidate.bucketKey === line.bucketKey;
        const scriptRun =
          (candidate.script ?? false) !== (line.script ?? false) &&
          line.left >= candidate.left &&
          line.left + line.width <= candidate.right;
        if (candidate.source === "drawing" || line.source === "drawing") {
          const closeBaseline =
            Math.abs(candidate.top - line.top) <= Math.min(candidate.height, line.height) * 0.5;
          if (!sameBaseline && !closeBaseline) return false;
        }
        if (candidate.columnKey !== line.columnKey) return false;
        let gap = 0.1;
        if (candidate.source === "table" && line.source === "table") {
          gap = Math.max(0.002, line.height * 4.3);
        } else if (
          sameBaseline ||
          (candidate.source === "drawing" &&
            line.source === "drawing" &&
            Math.min(
              Math.abs(candidate.top - line.top),
              Math.abs(candidate.bottom - (line.top + line.height)),
            ) <=
              Math.min(candidate.height, line.height) * 0.18)
        ) {
          gap = Number.POSITIVE_INFINITY;
        }
        const sameVisualRow =
          Math.abs(candidate.center - center) <= height * 0.3 ||
          Math.abs(candidate.top - line.top) <= Math.min(candidate.height, line.height) * 0.55;
        const connected =
          candidate.right >= line.left - gap && line.left + line.width >= candidate.left - gap;

        if (candidate.source === "table" && line.source === "table") {
          return (
            sameVisualRow &&
            (candidate.rowKey == null || line.rowKey == null || candidate.rowKey === line.rowKey) &&
            Math.min(candidate.bottom, line.top + line.height) -
              Math.max(candidate.top, line.top) >=
              Math.min(candidate.height, line.height) * 0.5
          );
        }
        return (
          sameVisualRow &&
          (connected ||
            sameBaseline ||
            scriptRun ||
            Math.max(candidate.height, line.height) / Math.min(candidate.height, line.height) <=
              1.2) &&
          Math.min(candidate.bottom, line.top + line.height) - Math.max(candidate.top, line.top) >=
            Math.min(candidate.height, line.height) * 0.5
        );
      });
      if (group) {
        extendGroup(group, line);
        continue;
      }
      groups.push({
        left: line.left,
        right: line.left + line.width,
        top: line.top,
        bottom: line.top + line.height,
        center,
        height: line.height,
        textRuns: line.runs ?? [{ left: line.left, text: line.text }],
        ...(line.source ? { source: line.source } : {}),
        ...(line.script ? { script: line.script } : {}),
        ...(line.marker ? { marker: line.marker } : {}),
        ...(line.bucketKey == null ? {} : { bucketKey: line.bucketKey }),
        ...(line.rowKey == null ? {} : { rowKey: line.rowKey }),
        ...(line.columnKey == null ? {} : { columnKey: line.columnKey }),
        ...(line.textBoxKey == null ? {} : { textBoxKey: line.textBoxKey }),
      });
    }

    lines.push(
      ...groups
        .sort((left, right) => left.top - right.top || left.left - right.left)
        .map((group) => emit(group, pageInfo.page)),
    );
  }

  return { pageCount: input.pageCount, pages: input.pages, lines, graphics: input.graphics };
}
