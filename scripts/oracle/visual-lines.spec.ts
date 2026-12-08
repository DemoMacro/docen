import { describe, expect, it } from "vitest";

import type { StructuredPdf } from "./pdf";
import { coalesceVisualLines } from "./visual-lines";

describe("oracle visual line coalescing", () => {
  it("joins table fragments sharing a visual row", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 794, height: 1123 }],
      lines: [
        {
          page: 1,
          text: "00",
          left: 0.1,
          top: 0.1,
          width: 0.04,
          height: 0.02,
          source: "table",
        },
        {
          page: 1,
          text: "01",
          left: 0.3,
          top: 0.101,
          width: 0.04,
          height: 0.02,
          source: "table",
        },
        { page: 1, text: "next", left: 0.1, top: 0.15, width: 0.1, height: 0.02 },
      ],
    };

    const [tableRow, paragraph] = coalesceVisualLines(input).lines;
    expect(tableRow).toEqual({
      page: 1,
      left: 0.1,
      top: 0.1,
      width: expect.closeTo(0.24),
      height: 0.02,
      text: "00 01",
      runs: [
        { left: 0.1, text: "00" },
        { left: 0.3, text: "01" },
      ],
    });
    expect(paragraph).toEqual({
      page: 1,
      left: 0.1,
      top: 0.15,
      width: 0.1,
      height: 0.02,
      text: "next",
    });
  });

  it("keeps overlapping table fragments from different rows separate", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 794, height: 1123 }],
      lines: [
        {
          page: 1,
          text: "first left",
          left: 0.1,
          top: 0.1,
          width: 0.08,
          height: 0.02,
          source: "table",
          rowKey: 1,
        },
        {
          page: 1,
          text: "second right",
          left: 0.3,
          top: 0.109,
          width: 0.08,
          height: 0.02,
          source: "table",
          rowKey: 2,
        },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual([
      "first left",
      "second right",
    ]);
  });

  it("joins overlapping table fragments with the same row identity", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 794, height: 1123 }],
      lines: [
        {
          page: 1,
          text: "left",
          left: 0.1,
          top: 0.1,
          width: 0.04,
          height: 0.02,
          source: "table",
          rowKey: 3,
        },
        {
          page: 1,
          text: "right",
          left: 0.3,
          top: 0.109,
          width: 0.04,
          height: 0.02,
          source: "table",
          rowKey: 3,
        },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual(["left right"]);
  });

  it("keeps body text in different flow columns separate", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 794, height: 1123 }],
      lines: [
        {
          page: 1,
          text: "left column",
          left: 0.1,
          top: 0.1,
          width: 0.1,
          height: 0.02,
          columnKey: 0,
        },
        {
          page: 1,
          text: "right column",
          left: 0.55,
          top: 0.1,
          width: 0.1,
          height: 0.02,
          columnKey: 640,
        },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual([
      "left column",
      "right column",
    ]);
  });

  it("keeps adjacent paragraphs separate", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 794, height: 1123 }],
      lines: [
        { page: 1, text: "first", left: 0.1, top: 0.1, width: 0.1, height: 0.02 },
        { page: 1, text: "second", left: 0.1, top: 0.13, width: 0.1, height: 0.02 },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual(["first", "second"]);
  });

  it("drops duplicated shadow copies of the same text", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 1280, height: 720 }],
      lines: [
        { page: 1, text: "Label", left: 0.2, top: 0.2, width: 0.1, height: 0.03 },
        { page: 1, text: "Label", left: 0.201, top: 0.201, width: 0.1, height: 0.03 },
      ],
    };

    expect(coalesceVisualLines(input).lines).toHaveLength(1);
  });

  it("keeps chart titles away from same-band axis ticks", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 1280, height: 720 }],
      lines: [
        { page: 1, text: "Title", left: 0.53, top: 0.31, width: 0.21, height: 0.025 },
        { page: 1, text: "5", left: 0.12, top: 0.32, width: 0.005, height: 0.015 },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual(["Title", "5"]);
  });

  it("joins separated shape labels on one visual row", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 1280, height: 720 }],
      lines: [
        { page: 1, text: "A", left: 0.05, top: 0.2, width: 0.01, height: 0.03 },
        { page: 1, text: "B", left: 0.2, top: 0.2, width: 0.01, height: 0.03 },
        { page: 1, text: "C", left: 0.45, top: 0.2, width: 0.01, height: 0.03 },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual(["A B C"]);
  });

  it("keeps different drawing baselines separate", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 1280, height: 720 }],
      lines: [
        {
          page: 1,
          text: "outside",
          left: 0.2,
          top: 0.2,
          width: 0.04,
          height: 0.014,
          source: "drawing",
          bucketKey: 80,
        },
        {
          page: 1,
          text: "inside",
          left: 0.6,
          top: 0.208,
          width: 0.04,
          height: 0.014,
          source: "drawing",
          bucketKey: 90,
        },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual([
      "outside",
      "inside",
    ]);
  });

  it("keeps different-sized disconnected labels separate", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 1280, height: 720 }],
      lines: [
        { page: 1, text: "small", left: 0.1, top: 0.2, width: 0.05, height: 0.02, bucketKey: 30 },
        { page: 1, text: "large", left: 0.3, top: 0.2, width: 0.12, height: 0.03, bucketKey: 40 },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual(["small", "large"]);
  });

  it("joins a superscript run into its containing visual line", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 1280, height: 720 }],
      lines: [
        { page: 1, text: "2 page subtitle", left: 0.34, top: 0.56, width: 0.31, height: 0.06 },
        {
          page: 1,
          text: "nd",
          left: 0.36,
          top: 0.564,
          width: 0.03,
          height: 0.038,
          script: true,
        },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual([
      "2 page subtitle nd",
    ]);
  });

  it("sorts coalesced runs by visual position", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 1280, height: 720 }],
      lines: [
        { page: 1, text: "bbb", left: 0.36, top: 0.564, width: 0.03, height: 0.038, script: true },
        { page: 1, text: "aaa", left: 0.34, top: 0.56, width: 0.02, height: 0.02 },
        { page: 1, text: "ccc", left: 0.39, top: 0.56, width: 0.02, height: 0.02 },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual(["aaa bbb ccc"]);
  });

  it("keeps extractor runs when another line joins their row", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 1280, height: 720 }],
      lines: [
        {
          page: 1,
          text: "bbb",
          left: 0.221,
          top: 0.126,
          width: 0.018,
          height: 0.009,
          runs: [{ left: 0.221, text: "bbb" }],
        },
        {
          page: 1,
          text: "aaa ccc",
          left: 0.195,
          top: 0.126,
          width: 0.059,
          height: 0.015,
          runs: [
            { left: 0.195, text: "aaa" },
            { left: 0.239, text: "ccc" },
          ],
        },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual(["aaa bbb ccc"]);
  });

  it("joins nearby drawing controls that share a row", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 1280, height: 720 }],
      lines: [
        {
          page: 1,
          text: "Name",
          left: 0.09,
          top: 0.176,
          width: 0.045,
          height: 0.026,
          source: "drawing",
          bucketKey: 64,
        },
        {
          page: 1,
          text: "Custom Label",
          left: 0.316,
          top: 0.175,
          width: 0.118,
          height: 0.037,
          source: "drawing",
          bucketKey: 92,
        },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual([
      "Name Custom Label",
    ]);
  });

  it("preserves neighboring chart and SmartArt labels as separate text rows", () => {
    const pages = [{ page: 1, width: 1280, height: 720 }];
    const lines: StructuredPdf["lines"] = [
      { page: 1, text: "2", left: 0.12, top: 0.2, width: 0.03, height: 0.02, source: "label" },
      { page: 1, text: "Body", left: 0.16, top: 0.2, width: 0.04, height: 0.02 },
      {
        page: 1,
        text: "Series 2",
        left: 0.35,
        top: 0.2,
        width: 0.04,
        height: 0.02,
        source: "label",
      },
    ];
    const coalesced = coalesceVisualLines({ pageCount: 1, pages, lines });
    expect(coalesced.lines.map((line) => line.text)).toEqual(["2", "Body", "Series 2"]);
    expect(coalesceVisualLines(coalesced)).toEqual(coalesced);
  });

  it("joins text fragments within one slide text box and keeps other boxes separate", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 960, height: 540 }],
      lines: [
        { page: 1, left: 0.1, top: 0.3, width: 0.03, height: 0.02, text: "First", textBoxKey: 0 },
        { page: 1, left: 0.14, top: 0.3, width: 0.03, height: 0.02, text: "box", textBoxKey: 0 },
        {
          page: 1,
          left: 0.18,
          top: 0.3,
          width: 0.04,
          height: 0.02,
          text: "Second box",
          textBoxKey: 1,
        },
      ],
    };
    const coalesced = coalesceVisualLines(input);
    expect(coalesced.lines.map((line) => line.text)).toEqual(["First box", "Second box"]);
    expect(coalesceVisualLines(coalesced)).toEqual(coalesced);
  });

  it("joins drawing controls across the full shared visual row", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 1280, height: 720 }],
      lines: [
        {
          page: 1,
          text: "outside",
          left: 0.29,
          top: 0.2,
          width: 0.06,
          height: 0.014,
          source: "drawing",
          bucketKey: 21,
        },
        {
          page: 1,
          text: "inside",
          left: 0.79,
          top: 0.201,
          width: 0.05,
          height: 0.014,
          source: "drawing",
          bucketKey: 22,
        },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual(["outside inside"]);
  });

  it("keeps distant drawing text separate when mixed font sizes have different baselines", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 1280, height: 720 }],
      lines: [
        {
          page: 1,
          text: "normal",
          left: 0.05,
          top: 0.36,
          width: 0.24,
          height: 0.056,
          source: "drawing",
        },
        {
          page: 1,
          text: "scaled",
          left: 0.43,
          top: 0.35,
          width: 0.16,
          height: 0.044,
          source: "drawing",
        },
        {
          page: 1,
          text: "first",
          left: 0.05,
          top: 0.08,
          width: 0.21,
          height: 0.056,
          source: "drawing",
        },
        {
          page: 1,
          text: "second",
          left: 0.43,
          top: 0.09,
          width: 0.14,
          height: 0.044,
          source: "drawing",
        },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual([
      "first second",
      "scaled",
      "normal",
    ]);
  });

  it("prefers the shared visual row when extractor buckets differ", () => {
    const input: StructuredPdf = {
      pageCount: 1,
      pages: [{ page: 1, width: 1280, height: 720 }],
      lines: [
        {
          page: 1,
          text: "left",
          left: 0.05,
          top: 0.2,
          width: 0.02,
          height: 0.014,
          bucketKey: 33,
        },
        {
          page: 1,
          text: "right",
          left: 0.2,
          top: 0.201,
          width: 0.02,
          height: 0.014,
          bucketKey: 33,
        },
        {
          page: 1,
          text: "next",
          left: 0.5,
          top: 0.202,
          width: 0.02,
          height: 0.014,
          bucketKey: 34,
        },
      ],
    };

    expect(coalesceVisualLines(input).lines.map((line) => line.text)).toEqual(["left right next"]);
  });
});
