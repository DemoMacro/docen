// @vitest-environment happy-dom
// Per-render cost of the editor's canvas pipeline, by document size: the
// JSON → Options compile, the Options → blocks projection, and pagination
// cold (first pass), warm (same blocks), and after one edit (fresh blocks,
// warm text caches — what a keystroke pays). Run with `pnpm exec vp test bench`.

import {
  TextMeasurer,
  browserFontMetrics,
  layoutFlowSections,
  type FlowSection,
} from "@docen/layout";
import type { JSONContent } from "@tiptap/core";
import { bench, describe } from "vitest";

// happy-dom's OffscreenCanvas hands back a null context; the setup file's
// HTMLCanvasElement stub is the measurable one.
Object.defineProperty(globalThis, "OffscreenCanvas", { configurable: true, value: undefined });

import { compileDocument } from "../src";
import { projectDocument } from "../src/layout";

const styles = {
  paragraphStyles: [
    {
      id: "Normal",
      default: true,
      paragraph: { spacing: { line: 360, lineRule: "auto" } },
      run: { size: 21, font: { ascii: "Times New Roman", eastAsia: "SimSun" } },
    },
    {
      id: "Heading1",
      basedOn: "Normal",
      paragraph: { spacing: { before: 240, after: 120 }, keepNext: true },
      run: { size: 32, bold: true, color: "2F5496" },
    },
  ],
  default: { document: { paragraph: { spacing: { after: 160 } }, run: { size: 21 } } },
};
const sectionProperties = {
  pageSize: { width: 11906, height: 16838 },
  pageMargin: { top: 1440, bottom: 1440, left: 1800, right: 1800 },
};

/** `clauses` × (a keepNext heading + a three-line CJK body paragraph). */
function build(clauses: number, editAt = -1): JSONContent {
  const content: JSONContent[] = [];
  for (let i = 1; i <= clauses; i++) {
    content.push({
      type: "paragraph",
      attrs: { heading: "Heading1" },
      content: [{ type: "text", text: `第 ${i} 条` }],
    });
    content.push({
      type: "paragraph",
      attrs: i % 2 === 0 ? { alignment: "both", indent: { firstLine: 480 } } : {},
      content: [
        { type: "text", text: "本条", marks: [{ type: "bold" }] },
        { type: "text", text: "规定", marks: [{ type: "italic" }] },
        { type: "text", text: "了排版行为，", marks: [{ type: "underline" }] },
        {
          type: "text",
          text:
            i === editAt
              ? "改"
              : `第 ${i} 款的正文内容与格式。这是一段较长的中文正文，用来模拟真实稿件中每个段落有若干行文字的情况，以便测量排版开销。`,
          marks: [{ type: "textStyle", attrs: { color: "C00000", size: 24 } }],
        },
      ],
    });
  }
  return { type: "doc", attrs: { styles, sectionProperties }, content };
}

const measurer = new TextMeasurer(browserFontMetrics);
const flowOf = (sections: ReturnType<typeof projectDocument>["sections"]): FlowSection[] =>
  sections.map((section) => ({
    blocks: section.blocks,
    opts: {
      ...section.flow,
      columns: section.columns,
      footnoteDefinitions: section.footnoteDefinitions,
    },
  }));
const render = (model: JSONContent) =>
  layoutFlowSections(flowOf(projectDocument(compileDocument(model)).sections), measurer);

const SMALL = 100;
const LARGE = 1600;

describe("render pipeline", () => {
  bench("compile + project + layout (200 paragraphs)", () => {
    render(build(SMALL));
  });

  bench("compile (3200 paragraphs)", () => {
    compileDocument(build(LARGE));
  });

  bench("project (3200 paragraphs)", () => {
    projectDocument(compileDocument(build(LARGE)));
  });

  const flow = flowOf(projectDocument(compileDocument(build(LARGE))).sections);
  bench("layout, warm blocks (3200 paragraphs)", () => {
    layoutFlowSections(flow, measurer);
  });

  const edited = build(LARGE, Math.floor(LARGE / 5));
  bench("compile + project + layout after one edit (3200 paragraphs)", () => {
    render(edited);
  });
});
