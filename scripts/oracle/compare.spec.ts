import { describe, expect, it } from "vitest";

import { compareStructuredPdf, reviewOraclePair } from "./compare";
import type { StructuredPdf } from "./pdf";

const page = { page: 1, width: 794, height: 1123 };

const pdf = (top: number): StructuredPdf => ({
  pageCount: 1,
  pages: [page],
  lines: [{ page: 1, text: "heading", left: 0.1, top, width: 0.3, height: 0.02 }],
});

describe("structured oracle comparison", () => {
  it("compares page aspect ratio across projection and PDF units", () => {
    const projection = {
      pageCount: 1,
      pages: [{ page: 1, width: 794, height: 1123 }],
      lines: [{ page: 1, text: "heading", left: 0.1, top: 0.1, width: 0.3, height: 0.02 }],
    };
    const oracle = {
      pageCount: 1,
      pages: [{ page: 1, width: 595.3, height: 841.9 }],
      lines: [{ page: 1, text: "heading", left: 0.1, top: 0.1, width: 0.25, height: 0.02 }],
    };
    expect(compareStructuredPdf(oracle, projection).pageGeometryRatio).toBe(1);
  });

  it("matches normalized text within page-relative tolerance", () => {
    const report = compareStructuredPdf(pdf(0.1), pdf(0.11));
    expect(report).toMatchObject({ pageCount: true, matchedLines: 1, expectedLines: 1 });
  });

  it("ignores extractor-inserted spaces around inline punctuation", () => {
    const oracle = {
      pageCount: 1,
      pages: [page],
      lines: [
        {
          page: 1,
          text: "built - in end - user UI .",
          left: 0.1,
          top: 0.1,
          width: 0.3,
          height: 0.02,
        },
      ],
    };
    const projection = {
      pageCount: 1,
      pages: [page],
      lines: [
        { page: 1, text: "built-in end-user UI.", left: 0.1, top: 0.1, width: 0.3, height: 0.02 },
      ],
    };
    expect(compareStructuredPdf(oracle, projection).matchedLines).toBe(1);
  });

  it("ignores extractor-inserted spaces before commas", () => {
    const oracle = pdf(0.1);
    oracle.lines[0]!.text = "one , two , three ,";
    const projection = pdf(0.1);
    projection.lines[0]!.text = "one, two, three,";
    expect(compareStructuredPdf(oracle, projection).matchedLines).toBe(1);
  });

  it("ignores extractor-inserted spaces inside a word", () => {
    const oracle = pdf(0.1);
    oracle.lines[0]!.text = "F ooter";
    const projection = pdf(0.1);
    projection.lines[0]!.text = "Footer";
    expect(compareStructuredPdf(oracle, projection).matchedLines).toBe(1);
  });

  it("ignores extractor-inserted spaces around text with tab leaders", () => {
    const oracle = pdf(0.1);
    oracle.lines[0]!.text = "row fs ................................ 1";
    const projection = pdf(0.1);
    projection.lines[0]!.text = "row fs 1";
    expect(compareStructuredPdf(oracle, projection).matchedLines).toBe(1);
  });

  it("ignores extractor-specific private-use glyph decorations", () => {
    const oracle = pdf(0.1);
    oracle.lines[0]!.text = "label";
    const projection = pdf(0.1);
    projection.lines[0]!.text = "label \uF020";
    expect(compareStructuredPdf(oracle, projection).matchedLines).toBe(1);
  });

  it("ignores private-use-only extractor rows", () => {
    const oracle = pdf(0.1);
    oracle.lines.push({ ...oracle.lines[0]!, text: "\uF0A7", left: 0.12 });
    const projection = pdf(0.1);
    expect(compareStructuredPdf(oracle, projection).expectedLines).toBe(1);
  });

  it("maps Symbol bullets extracted from WPS to Unicode bullets", () => {
    const word = pdf(0.1);
    const wps = pdf(0.1);
    const projection = pdf(0.1);
    word.lines[0]!.text = "\u2022 item";
    wps.lines[0]!.text = "\uF0B7 item";
    projection.lines[0]!.text = "\u2022 item";
    const review = reviewOraclePair(word, wps, projection);
    expect(review.decision).toBe("pass");
    expect(review.wordVote).toBe(true);
    expect(review.wpsVote).toBe(true);
  });

  it("accepts bullets omitted by a PDF extractor", () => {
    const word = pdf(0.1);
    const wps = pdf(0.1);
    const projection = pdf(0.1);
    word.lines[0]!.text = "• item";
    wps.lines[0]!.text = " item";
    projection.lines[0]!.text = "• item";
    const review = reviewOraclePair(word, wps, projection);
    expect(review.decision).toBe("pass");
    expect(review.wordVote).toBe(true);
    expect(review.wpsVote).toBe(true);
  });

  it("ignores projection-only break markers", () => {
    const oracle = pdf(0.1);
    const projection = pdf(0.1);
    projection.lines.push({
      page: 1,
      text: "page break",
      left: 0.1,
      top: 0.5,
      width: 0.12,
      height: 0.02,
      marker: true,
    });
    const report = compareStructuredPdf(oracle, projection);
    expect(report.expectedLines).toBe(1);
    expect(report.actualLines).toBe(1);
    expect(report.failures).toEqual([]);
  });

  it("compares real list markers emitted by projection", () => {
    const oracle = pdf(0.1);
    oracle.lines[0]!.text = "\u2022 First level";
    const projection = pdf(0.1);
    projection.lines[0]!.text = "\u2022 First level";
    projection.lines[0]!.marker = true;
    projection.lines[0]!.markerKind = "bullet";
    expect(compareStructuredPdf(oracle, projection)).toMatchObject({
      matchedLines: 1,
      expectedLines: 1,
    });
  });

  it("matches bullet-prefix rows when projection extracts markers separately", () => {
    const oracle = pdf(0.1);
    oracle.lines[0]!.text = "⚫ First level";
    oracle.lines[0]!.left = 0.156;
    const projection = {
      pageCount: 1,
      pages: [page],
      lines: [
        { page: 1, text: "First level", left: 0.188, top: 0.1, width: 0.088, height: 0.04 },
        {
          page: 1,
          text: "⚫",
          left: 0.156,
          top: 0.116,
          width: 0.008,
          height: 0.018,
          marker: true,
          markerKind: "bullet",
        },
      ],
    } satisfies StructuredPdf;

    expect(compareStructuredPdf(oracle, projection)).toMatchObject({
      matchedLines: 1,
      expectedLines: 1,
    });
  });

  it("matches plain oracle text against a projection bullet-marker row", () => {
    const oracle = pdf(0.1);
    oracle.lines[0]!.text = "First level";
    oracle.lines[0]!.left = 0.156;
    const projection = pdf(0.1);
    projection.lines[0]!.text = "First level";
    projection.lines[0]!.left = 0.125;
    projection.lines[0]!.marker = true;
    projection.lines[0]!.markerKind = "bullet";

    expect(compareStructuredPdf(oracle, projection)).toMatchObject({
      matchedLines: 1,
      expectedLines: 1,
    });
  });

  it("rejects position drift beyond the tolerance", () => {
    const report = compareStructuredPdf(pdf(0.1), pdf(0.15));
    expect(report.failures.join(" ")).toContain("structured text ratio");
  });

  it("requires both votes when Word and WPS agree", () => {
    const word = pdf(0.1);
    const wps = pdf(0.1);
    expect(reviewOraclePair(word, wps, pdf(0.1)).decision).toBe("pass");
    expect(reviewOraclePair(word, wps, pdf(0.14)).decision).toBe("fail");
  });

  it("treats an oracle split as pass only when projection matches one oracle", () => {
    const word = pdf(0.1);
    const wps = pdf(0.5);
    expect(reviewOraclePair(word, wps, word).decision).toBe("oracle-split");
    expect(reviewOraclePair(word, wps, pdf(0.15)).decision).toBe("fail");
  });
});
