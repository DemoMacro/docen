import { describe, expect, it } from "vitest";

import { richTextLinesOf } from "./rich-text";

const base = {
  fontSize: 12,
  fontFamily: "Aptos",
  fontWeight: "normal" as const,
  fontStyle: "normal" as const,
  fill: "#000000",
};

describe("richTextLinesOf", () => {
  it("retains run styling and joins adjacent equivalent runs", () => {
    const lines = richTextLinesOf(
      [
        { text: "A", properties: { bold: true } },
        { text: "B", properties: { bold: true } },
        { text: "C", properties: { color: { rgb: "FFFF0000" }, underline: "single" } },
      ],
      base,
      100,
      false,
      (color, fallback) => (color?.rgb ? `#${color.rgb.slice(-6)}` : fallback),
      (text, style) => text.length * style.fontSize,
    );

    expect(lines).toHaveLength(1);
    expect(lines[0]?.segments).toEqual([
      expect.objectContaining({ text: "AB", fontWeight: "bold", fontFamily: "Aptos" }),
      expect.objectContaining({ text: "C", fill: "#FF0000", textDecoration: "under" }),
    ]);
  });

  it("wraps by measured character width and preserves explicit line breaks", () => {
    const lines = richTextLinesOf(
      [{ text: "abcd\nef" }],
      base,
      24,
      true,
      (_color, fallback) => fallback,
      (text, style) => text.length * style.fontSize,
    );

    expect(lines.map((line) => line.segments.map((segment) => segment.text).join(""))).toEqual([
      "ab",
      "cd",
      "ef",
    ]);
    expect(lines.map(({ start, end }) => [start, end])).toEqual([
      [0, 2],
      [2, 4],
      [5, 7],
    ]);
    expect(lines.map((line) => line.advances)).toEqual([
      [12, 12],
      [12, 12],
      [12, 12],
    ]);
  });

  it("keeps the empty line after a trailing line break", () => {
    const lines = richTextLinesOf(
      [{ text: "alpha\n" }],
      base,
      100,
      false,
      (_color, fallback) => fallback,
      (text, style) => text.length * style.fontSize,
    );

    expect(
      lines.map(({ start, end, segments }) => ({
        start,
        end,
        text: segments.map(({ text }) => text).join(""),
      })),
    ).toEqual([
      { start: 0, end: 5, text: "alpha" },
      { start: 6, end: 6, text: "" },
    ]);
  });

  it("uses shaped segment widths for caret advances", () => {
    const lines = richTextLinesOf(
      [{ text: "AV" }],
      base,
      100,
      false,
      (_color, fallback) => fallback,
      (text, style) => (text === "AV" ? 18 : text.length * style.fontSize),
    );

    expect(lines[0]?.advances).toEqual([12, 6]);
    expect(lines[0]?.segments[0]?.width).toBe(18);
    expect(lines[0]?.width).toBe(18);
  });

  it("keeps caret geometry aligned with rich run sizes", () => {
    const lines = richTextLinesOf(
      [{ text: "a" }, { text: "B", properties: { size: 18 } }, { text: "\nc" }],
      base,
      20,
      true,
      (_color, fallback) => fallback,
      (text, style) => text.length * style.fontSize,
    );

    expect(lines.map(({ start, end, advances }) => ({ start, end, advances }))).toEqual([
      { start: 0, end: 1, advances: [12] },
      { start: 1, end: 2, advances: [24] },
      { start: 3, end: 4, advances: [12] },
    ]);
    expect(lines.map((line) => line.height)).toEqual([
      expect.closeTo(14.4),
      expect.closeTo(28.8),
      expect.closeTo(14.4),
    ]);
  });

  it("applies run size and vertical alignment", () => {
    const lines = richTextLinesOf(
      [{ text: "x", properties: { size: 18, vertAlign: "superscript", strike: true } }],
      base,
      100,
      false,
      (_color, fallback) => fallback,
      (text, style) => text.length * style.fontSize,
    );

    expect(lines[0]?.segments[0]).toMatchObject({
      fontSize: 24,
      verticalAlign: "superscript",
      textDecoration: "delete",
    });
  });

  it("inherits cell decorations but respects an explicit run reset", () => {
    const lines = richTextLinesOf(
      [{ text: "inherited" }, { text: " reset", properties: { underline: "none", strike: false } }],
      { ...base, textDecoration: "under-delete", verticalAlign: "subscript" },
      200,
      false,
      (_color, fallback) => fallback,
      (text, style) => text.length * style.fontSize,
    );

    expect(lines[0]?.segments).toEqual([
      expect.objectContaining({
        text: "inherited",
        textDecoration: "under-delete",
        verticalAlign: "subscript",
      }),
      expect.objectContaining({ text: " reset", verticalAlign: "subscript" }),
    ]);
    expect(lines[0]?.segments[1]).not.toHaveProperty("textDecoration");
  });
});
