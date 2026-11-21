import { describe, expect, it } from "vitest";

import { browserFontMetrics, clearFontMetricCache } from "./font";
import { WORD_FONT_METRICS, wordLineRatio } from "./font-metrics-data";
import { cssFamilyOf } from "./text/measure";

describe("word font metrics table", () => {
  it("computes Word's formula ratio from the OS/2 tables", () => {
    // CJK leading: SimSun's published Word ratio (220 + 36 + 2×38) / 256 = 1.296875.
    expect(wordLineRatio({ upem: 256, winAscent: 220, winDescent: 36, cjkLeading: true })).toBe(
      1.296875,
    );
    // Latin cores carry no leading: Calibri = (1950 + 550) / 2048 — the COM-
    // measured single spacing (13.35pt at 11pt ≈ 1.214) matches the bare pair.
    expect(wordLineRatio({ upem: 2048, winAscent: 1854, winDescent: 434 })).toBeCloseTo(
      1.1171875,
      7,
    );
  });

  it("resolves localized family aliases to the same face", () => {
    expect(WORD_FONT_METRICS["宋体"]).toBe(WORD_FONT_METRICS.simsun);
    expect(WORD_FONT_METRICS["微软雅黑"]).toEqual(WORD_FONT_METRICS["microsoft yahei"]);
  });

  it("substitutes metric-compatible LibreOffice faces", () => {
    expect(WORD_FONT_METRICS["liberation serif"]).toBe(WORD_FONT_METRICS["times new roman"]);
    expect(wordLineRatio(WORD_FONT_METRICS["times new roman"]!)).toBe(1.15);
    expect(WORD_FONT_METRICS.carlito).toBe(WORD_FONT_METRICS.calibri);
    expect(cssFamilyOf("Liberation Serif")).toBe('"Times New Roman", serif');
    expect(cssFamilyOf("Calibri")).toBe('"Calibri", serif');
  });

  it("replaces newer Word theme faces with their measured metric peer", () => {
    expect(WORD_FONT_METRICS.aptos).toBe(WORD_FONT_METRICS.arial);
    expect(WORD_FONT_METRICS["aptos display"]).toBe(WORD_FONT_METRICS.arial);
    expect(cssFamilyOf("Aptos")).toBe('"Arial", serif');
    expect(cssFamilyOf("Aptos Display")).toBe('"Arial", serif');
  });

  it("serves tabulated faces Word's ratio without probing", () => {
    clearFontMetricCache();
    // Node has no DOM: the probe path returns the 1.2 fallback, so a
    // non-1.2 answer proves the table was consulted.
    expect(browserFontMetrics.normalRatio({ family: "SimSun" })).toBe(1.296875);
    expect(browserFontMetrics.normalRatio({ family: "宋体", bold: true })).toBe(1.296875);
    expect(browserFontMetrics.normalRatio({ family: " Arial " })).toBeCloseTo(1.1171875, 7);
  });

  it("falls back to the probe ratio for untabulated families", () => {
    clearFontMetricCache();
    expect(browserFontMetrics.normalRatio({ family: "NotARealFont" })).toBe(1.2);
  });
});
