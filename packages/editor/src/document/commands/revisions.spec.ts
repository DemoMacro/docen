// @vitest-environment node
import { Deletion, Document, Insertion, Paragraph } from "@docen/docx";
import { Editor, Node as TextNode } from "@docen/docx/core";
import { describe, expect, it } from "vitest";

import { RevisionsCommands } from "./revisions";

const Text = TextNode.create({ name: "text", group: "inline" });

describe("RevisionsCommands", () => {
  it("skips rebuilding the revisions pane while its task pane is closed", () => {
    const editor = new Editor({
      element: null,
      extensions: [Document, Paragraph, Text, Insertion, Deletion],
      content: {
        type: "doc",
        content: [
          {
            type: "paragraph",
            content: [
              {
                type: "text",
                text: "added",
                marks: [
                  { type: "insertion", attrs: { id: "1", author: "Reviewer", date: "2026-01-01" } },
                ],
              },
            ],
          },
        ],
      },
    });

    const taskPane = { open: false };
    const attrs = new Map<string, string>();
    const pane = {
      revisions: undefined as string | undefined,
      closest: (selector: string) => (selector === "docen-task-pane" ? taskPane : null),
      setAttribute: (name: string, value: string) => attrs.set(name, value),
    };
    const hostEl = {
      shadowRoot: {
        querySelector: (selector: string) => (selector === "docen-revisions-pane" ? pane : null),
      },
    } as unknown as HTMLElement;

    const commands = new RevisionsCommands({
      editor: () => editor,
      bridge: () => undefined,
      element: () => hostEl,
    });

    // Closed: neither sync touches the pane.
    commands.syncRevisionsPane();
    commands.syncActiveRevision();
    expect(pane.revisions).toBeUndefined();
    expect(attrs.has("active-index")).toBe(false);

    // Open: the cards and the active index fill in.
    taskPane.open = true;
    commands.syncRevisionsPane();
    expect(JSON.parse(pane.revisions ?? "[]")).toHaveLength(1);
    expect(attrs.get("active-index")).toBe("0");

    editor.destroy();
  });
});
