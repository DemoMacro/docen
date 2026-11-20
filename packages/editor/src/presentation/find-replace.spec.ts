import type { PresentationOptions } from "@docen/pptx";
// @vitest-environment node
import { describe, expect, it } from "vitest";

import { replacePresentationText, scanPresentationText } from "./find-replace";

describe("presentation find and replace", () => {
  it("replaces text spanning runs without crossing paragraph boundaries", () => {
    const first = { text: "cross", bold: true };
    const second = { text: "run" };
    const otherParagraph = { text: "cross" };
    const presentation = {
      slides: [
        {
          children: [
            {
              shape: {
                textBody: {
                  paragraphs: [{ children: [first, second] }, { children: [otherParagraph] }],
                },
              },
            },
          ],
        },
      ],
    } satisfies PresentationOptions;

    const hits = scanPresentationText(presentation, "crossrun", false);
    expect(hits).toHaveLength(1);
    const edits = replacePresentationText(hits, "joined");
    expect(edits).toHaveLength(2);
    expect(first).toEqual({ text: "joined", bold: true });
    expect(second).toEqual({ text: "" });
    expect(otherParagraph).toEqual({ text: "cross" });

    for (const edit of edits) edit.run.text = edit.before;
    expect(first).toEqual({ text: "cross", bold: true });
    expect(second).toEqual({ text: "run" });
  });
});
