import type { StructuredPdf, StructuredTextLine } from "./pdf";

interface LineGroup {
  left: number;
  right: number;
  top: number;
  bottom: number;
  center: number;
  height: number;
  text: string[];
  source?: "table";
}

function extendGroup(group: LineGroup, line: StructuredTextLine): void {
  group.left = Math.min(group.left, line.left);
  group.right = Math.max(group.right, line.left + line.width);
  group.top = Math.min(group.top, line.top);
  group.bottom = Math.max(group.bottom, line.top + line.height);
  group.height = Math.max(group.height, line.height);
  group.center = Math.max(group.center, line.top + line.height / 2);
  group.text.push(line.text);
  group.source = line.source;
}

function emit(group: LineGroup, page: number): StructuredTextLine {
  return {
    page,
    left: group.left,
    top: group.top,
    width: group.right - group.left,
    height: group.height,
    text: group.text.join(" ").replace(/\s+/g, " ").trim(),
  };
}

export function coalesceVisualLines(input: Readonly<StructuredPdf>): StructuredPdf {
  const lines: StructuredTextLine[] = [];

  for (const pageInfo of input.pages) {
    const pageLines = input.lines
      .filter((line) => line.page === pageInfo.page)
      .sort((left, right) => left.left - right.left);
    const uniqueLines = pageLines.filter((line, index) => {
      return !pageLines.slice(0, index).some((previous) => {
        if (previous.text !== line.text) return false;
        const overlapX =
          Math.min(previous.left + previous.width, line.left + line.width) -
          Math.max(previous.left, line.left);
        const overlapY =
          Math.min(previous.top + previous.height, line.top + line.height) -
          Math.max(previous.top, line.top);
        return (
          overlapX >= Math.min(previous.width, line.width) * 0.5 &&
          overlapY >= Math.min(previous.height, line.height) * 0.5
        );
      });
    });
    const groups: LineGroup[] = [];

    for (const line of uniqueLines) {
      const height = line.height * 0.6;
      const center = line.top + line.height / 2;
      const gap = Math.max(0.002, line.height * 1.5);
      const group = groups.find((candidate) => {
        const sameVisualRow =
          Math.abs(candidate.center - center) <= height * 0.3 ||
          Math.abs(candidate.top - line.top) <= height * 0.3;
        if (candidate.source === "table" && line.source === "table") {
          return (
            sameVisualRow &&
            Math.min(candidate.bottom, line.top + line.height) -
              Math.max(candidate.top, line.top) >=
              Math.min(candidate.height, line.height) * 0.5
          );
        }
        return (
          candidate.right >= line.left - gap &&
          line.left + line.width >= candidate.left - gap &&
          sameVisualRow &&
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
        text: [line.text],
        ...(line.source ? { source: line.source } : {}),
      });
    }

    lines.push(
      ...groups
        .sort((left, right) => left.top - right.top || left.left - right.left)
        .map((group) => emit(group, pageInfo.page)),
    );
  }

  return { pageCount: input.pageCount, pages: input.pages, lines };
}
