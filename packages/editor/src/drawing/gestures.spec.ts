import { Document, Image, Paragraph } from "@docen/docx";
import { Editor, Node as TextNode } from "@docen/docx/core";
import { EMU_PER_PX } from "@docen/layout";
import { NodeSelection } from "@tiptap/pm/state";
// @vitest-environment happy-dom
import { describe, expect, it } from "vitest";

import { DocumentCommands } from "../document/extensions/commands";
import { DrawingGestures } from "./gestures";
import type { DrawingHit } from "./target";

const Text = TextNode.create({ name: "text", group: "inline" });

function editorWithFloatingImage(): Editor {
  return new Editor({
    element: null,
    extensions: [Document, Paragraph, Text, Image, DocumentCommands],
    content: {
      type: "doc",
      content: [
        {
          type: "paragraph",
          content: [
            {
              type: "image",
              attrs: {
                src: "data:,",
                width: 10,
                height: 10,
                floating: {
                  horizontalPosition: { relative: "margin", offset: 1000 },
                  verticalPosition: { relative: "paragraph", offset: 2000 },
                },
              },
            },
          ],
        },
      ],
    },
  });
}

function drawingGesturesOf(): {
  editor: Editor;
  gestures: DrawingGestures;
  hit: DrawingHit;
  cleanup: () => void;
} {
  const editor = editorWithFloatingImage();
  let nodePos = -1;
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === "image") nodePos = pos;
  });
  const page = document.createElement("div");
  document.body.append(page);
  const hit: DrawingHit = {
    page: 0,
    para: {},
    index: 0,
    kind: "drawing",
    x: 10,
    y: 20,
    width: 30,
    height: 40,
  };
  const gestures = new DrawingGestures({
    editor: () => editor,
    drawingSelection: () => nodePos,
    drawingBoxOf: (para, index) => ({ ...hit, para, index }),
    chartPartBoxes: () => [],
    applyChartValue: () => {},
    paragraphAt: () => null,
    pageAtPoint: () => null,
    pageHost: () => page,
    scale: () => 1,
  });
  return {
    editor,
    gestures,
    hit,
    cleanup: () => {
      gestures.destroy();
      editor.destroy();
      page.remove();
    },
  };
}

describe("DrawingGestures.nudge", () => {
  it("moves a selected floating drawing by page pixels and preserves selection", () => {
    const { editor, gestures, hit, cleanup } = drawingGesturesOf();
    gestures.select(hit);

    expect(gestures.nudge(1, -10)).toBe(true);
    const image = editor.state.doc.nodeAt(editor.state.selection.from)!;
    const floating = image.attrs.floating as {
      horizontalPosition: { offset: number };
      verticalPosition: { offset: number };
    };
    expect(floating.horizontalPosition.offset).toBe(1000 + EMU_PER_PX);
    expect(floating.verticalPosition.offset).toBe(2000 - 10 * EMU_PER_PX);
    expect(editor.state.selection).toBeInstanceOf(NodeSelection);

    cleanup();
  });

  it("does not partially nudge a multi-selection", () => {
    const { gestures, hit, cleanup } = drawingGesturesOf();
    gestures.select(hit);
    gestures.toggleMulti({ ...hit, index: 1 });

    expect(gestures.nudge(1, 0)).toBe(false);

    cleanup();
  });
});
