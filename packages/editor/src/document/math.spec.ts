import { describe, expect, it } from "vitest";

import { insertMathSymbol } from "./math";

describe("equation symbol insertion", () => {
  it("fills empty OMML structure slots in document order", () => {
    const data = JSON.stringify({
      math: {
        children: [{ fraction: { numerator: [{ text: "" }], denominator: [{ text: "" }] } }],
      },
    });

    const numerator = JSON.parse(insertMathSymbol(data, "a")!);
    expect(numerator.math.children[0].fraction.numerator).toEqual([{ text: "a" }]);
    expect(numerator.math.children[0].fraction.denominator).toEqual([{ text: "" }]);

    const denominator = JSON.parse(insertMathSymbol(JSON.stringify(numerator), "b")!);
    expect(denominator.math.children[0].fraction.denominator).toEqual([{ text: "b" }]);
  });

  it("appends symbols after structures with no empty slot", () => {
    const result = insertMathSymbol(JSON.stringify({ math: { children: [{ text: "x" }] } }), "+");

    expect(JSON.parse(result!).math.children).toEqual([{ text: "x" }, { text: "+" }]);
  });

  it("does not rewrite non-math passthrough data", () => {
    expect(insertMathSymbol(JSON.stringify({ bookmarkStart: { id: 1 } }), "x")).toBeNull();
    expect(insertMathSymbol("invalid", "x")).toBeNull();
  });
});
