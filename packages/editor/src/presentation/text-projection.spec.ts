// @vitest-environment happy-dom
import { textBlocks, type TextBodyOptions } from "@docen/pptx";
import { describe, expect, it } from "vitest";

describe("PPTX hyperlink text projection", () => {
  it("uses the theme hyperlink color and default underline", () => {
    const body: TextBodyOptions = {
      paragraphs: [{ children: [{ text: "link", hyperlink: { url: "https://example.com" } }] }],
    };

    const blocks = textBlocks(body, { themeColors: { hyperlink: "123456" } });

    expect(blocks[0]!.inline[0]).toMatchObject({
      text: "link",
      style: { color: "123456", underline: true },
    });
  });

  it("preserves explicit run color and underline settings", () => {
    const body: TextBodyOptions = {
      paragraphs: [
        {
          children: [
            {
              text: "link",
              fill: { type: "solid", color: "FF0000" },
              underline: "none",
              hyperlink: { url: "https://example.com" },
            },
          ],
        },
      ],
    };

    const inline = textBlocks(body)[0]!.inline[0]!;

    expect(inline).toMatchObject({ text: "link", style: { color: "FF0000" } });
    expect(inline).not.toHaveProperty("style.underline");
  });
});
