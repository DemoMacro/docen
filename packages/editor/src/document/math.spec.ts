import { describe, expect, it } from "vitest";

import {
  deleteMathTextAt,
  deleteMathTextForwardAt,
  insertMathSymbol,
  insertMathText,
  insertMathTextAt,
  moveMathTextCursor,
} from "./math";

describe("equation symbol insertion", () => {
  it("fills empty OMML structure slots in document order", () => {
    const data = JSON.stringify({
      math: {
        equations: [[{ fraction: { numerator: [{ text: "" }], denominator: [{ text: "" }] } }]],
      },
    });

    const numerator = JSON.parse(insertMathSymbol(data, "a")!);
    expect(numerator.math.equations[0][0].fraction.numerator).toEqual([{ text: "a" }]);
    expect(numerator.math.equations[0][0].fraction.denominator).toEqual([{ text: "" }]);

    const denominator = JSON.parse(insertMathSymbol(JSON.stringify(numerator), "b")!);
    expect(denominator.math.equations[0][0].fraction.denominator).toEqual([{ text: "b" }]);
  });

  it("appends symbols after structures with no empty slot", () => {
    const result = insertMathSymbol(
      JSON.stringify({ math: { equations: [[{ text: "x" }]] } }),
      "+",
    );

    expect(JSON.parse(result!).math.equations[0]).toEqual([{ text: "x" }, { text: "+" }]);
  });

  it("does not rewrite non-math passthrough data", () => {
    expect(insertMathSymbol(JSON.stringify({ bookmarkStart: { id: 1 } }), "x")).toBeNull();
    expect(insertMathSymbol("invalid", "x")).toBeNull();
  });
});

describe("equation text insertion", () => {
  it("appends keyboard text to the first math run", () => {
    const data = JSON.stringify({
      math: {
        equations: [[{ fraction: { numerator: [{ text: "a" }], denominator: [{ text: "" }] } }]],
      },
    });

    const result = JSON.parse(insertMathText(data, "b")!);
    expect(result.math.equations[0][0].fraction.numerator).toEqual([{ text: "ab" }]);
    expect(result.math.equations[0][0].fraction.denominator).toEqual([{ text: "" }]);
  });

  it("appends to a blank equation run", () => {
    const result = JSON.parse(
      insertMathText(JSON.stringify({ math: { equations: [[{ text: "" }]] } }), "x")!,
    );
    expect(result.math.equations).toEqual([[{ text: "x" }]]);
  });

  it("keeps a cursor in the same run across edits", () => {
    const first = insertMathTextAt(JSON.stringify({ math: { equations: [[{ text: "" }]] } }), "x");
    const second = insertMathTextAt(first!.data, "y", first!.cursor);
    const deleted = deleteMathTextAt(second!.data, second!.cursor);

    expect(JSON.parse(second!.data).math.equations).toEqual([[{ text: "xy" }]]);
    expect(JSON.parse(deleted!.data).math.equations).toEqual([[{ text: "x" }]]);
    expect(deleted!.cursor.offset).toBe(1);
  });

  it("moves between equation runs and deletes forward", () => {
    const data = JSON.stringify({
      math: { equations: [[{ text: "x" }, { text: "y" }]] },
    });
    const atStart = moveMathTextCursor(data, undefined, -1)!;
    const atEnd = moveMathTextCursor(data, atStart, 1)!;
    const atNext = moveMathTextCursor(data, atEnd, 1)!;
    const deleted = deleteMathTextForwardAt(data, atNext)!;

    expect(atStart.offset).toBe(0);
    expect(atNext.path).toEqual([1, "text"]);
    expect(atNext.offset).toBe(0);
    expect(JSON.parse(deleted.data).math.equations).toEqual([[{ text: "x" }, { text: "" }]]);
    expect(moveMathTextCursor(data, undefined, 1, true)?.path).toEqual([1, "text"]);
  });

  it("skips empty equations while moving between text runs", () => {
    const data = JSON.stringify({
      math: { equations: [[{ text: "x" }], [], [{ text: "y" }]] },
    });
    const atEnd = { equationIndex: 0, path: [0, "text"], offset: 1 };

    expect(moveMathTextCursor(data, atEnd, 1)).toEqual({
      equationIndex: 2,
      path: [0, "text"],
      offset: 0,
    });
  });

  it("does not rewrite non-math passthrough data", () => {
    expect(insertMathText(JSON.stringify({ bookmarkStart: { id: 1 } }), "x")).toBeNull();
    expect(insertMathText("invalid", "x")).toBeNull();
  });
});
