import { describe, expect, it } from "vitest";

import { projectMath } from "./math";

describe("projectMath", () => {
  it("lays out fractions with a rule and numerator/denominator", () => {
    const formula = projectMath(
      {
        equations: [
          [
            { fraction: { numerator: [{ text: "a" }], denominator: [{ text: "b" }] } },
            { text: "=c" },
          ],
        ],
      },
      16,
    );

    expect(formula.parts.filter((part) => part.text !== "").map((part) => part.text)).toEqual([
      "a",
      "b",
      "=c",
    ]);
    expect(formula.parts.some((part) => part.lineEndX !== undefined)).toBe(true);
    expect(formula.label).toBe("ab=c");
    expect(formula.heightPx).toBeGreaterThan(24);
    expect(formula.widthPx).toBeGreaterThan(20);
  });

  it("positions superscripts beside their base and reduces their size", () => {
    const formula = projectMath(
      {
        equations: [
          [
            {
              superScript: {
                children: [{ text: "x" }],
                superScript: [{ text: "2" }],
              },
            },
          ],
        ],
      },
      20,
    );
    const base = formula.parts.find((part) => part.text === "x")!;
    const exponent = formula.parts.find((part) => part.text === "2")!;

    expect(exponent.xPx).toBeGreaterThan(base.xPx);
    expect(exponent.yPx).toBeLessThan(base.yPx);
    expect(exponent.fontSizePx).toBeLessThan(base.fontSizePx!);
  });

  it("keeps canonical text paths on nested formula glyphs", () => {
    const formula = projectMath(
      {
        equations: [
          [
            {
              fraction: {
                numerator: [{ text: "a" }],
                denominator: [
                  {
                    superScript: {
                      children: [{ text: "x" }],
                      superScript: [{ text: "2" }],
                    },
                  },
                ],
              },
            },
          ],
        ],
      },
      16,
    );

    expect(formula.parts.find((part) => part.text === "a")?.sourcePath).toEqual([
      0,
      "fraction",
      "numerator",
      0,
      "text",
    ]);
    expect(formula.parts.find((part) => part.text === "x")?.sourcePath).toEqual([
      0,
      "fraction",
      "denominator",
      0,
      "superScript",
      "children",
      0,
      "text",
    ]);
    expect(formula.parts.find((part) => part.text === "2")?.sourcePath).toEqual([
      0,
      "fraction",
      "denominator",
      0,
      "superScript",
      "superScript",
      0,
      "text",
    ]);
    expect(formula.parts.find((part) => part.text === "2")?.equationIndex).toBe(0);

    const empty = projectMath({ equations: [[{ text: "" }]] }, 16);
    expect(empty.parts[0]).toMatchObject({
      text: "",
      equationIndex: 0,
      sourcePath: [0, "text"],
    });
  });

  it("keeps text paths distinct across equations and matrix cell shapes", () => {
    const formula = projectMath(
      {
        equations: [
          [{ text: "first" }],
          [
            {
              matrix: {
                rows: [[{ text: "object" }, [{ text: "array" }], "string"]],
              },
            },
          ],
        ],
      },
      16,
    );
    expect(formula.parts.find((part) => part.text === "first")).toMatchObject({
      equationIndex: 0,
      sourcePath: [0, "text"],
    });
    expect(formula.parts.find((part) => part.text === "object")).toMatchObject({
      equationIndex: 1,
      sourcePath: [0, "matrix", "rows", 0, 0, "text"],
    });
    expect(formula.parts.find((part) => part.text === "array")).toMatchObject({
      equationIndex: 1,
      sourcePath: [0, "matrix", "rows", 0, 1, 0, "text"],
    });
    expect(formula.parts.find((part) => part.text === "string")).toMatchObject({
      equationIndex: 1,
      sourcePath: [0, "matrix", "rows", 0, 2],
    });
  });

  it("lays out matrices as multiple rows with visible delimiters", () => {
    const formula = projectMath(
      {
        equations: [
          [
            {
              roundBrackets: {
                children: [
                  {
                    matrix: {
                      rows: [
                        [{ text: "1" }, { text: "2" }],
                        [{ text: "3" }, { text: "4" }],
                      ],
                    },
                  },
                ],
              },
            },
          ],
        ],
      },
      14,
    );

    const glyphs = formula.parts
      .map((part) => part.text)
      .filter((text): text is string => text !== undefined);
    expect(glyphs).toEqual(expect.arrayContaining(["(", ")", "1", "2", "3", "4"]));
    expect(formula.heightPx).toBeGreaterThan(30);
  });

  it("keeps no-bar fractions and multiple delimiter elements semantic", () => {
    const formula = projectMath(
      {
        equations: [
          [
            {
              fraction: {
                fractionType: "noBar",
                numerator: [{ text: "a" }],
                denominator: [{ text: "b" }],
              },
            },
            {
              angledBrackets: {
                elements: [[{ text: "x" }], [{ text: "y" }]],
                properties: { separatorCharacter: ";" },
              },
            },
          ],
        ],
      },
      16,
    );

    expect(formula.parts.some((part) => part.lineEndX !== undefined)).toBe(false);
    expect(formula.parts.map((part) => part.text).filter(Boolean)).toEqual(
      expect.arrayContaining(["a", "b", "⟨", ";", "x", "y", "⟩"]),
    );
  });

  it("applies math run properties to the painted part", () => {
    const formula = projectMath(
      {
        equations: [
          [
            {
              text: "x",
              properties: { style: "boldItalic" },
              runProperties: { size: 12, color: "C00000", font: "STIX Two Math" },
            },
          ],
        ],
      },
      16,
    );

    expect(formula.parts[0]).toMatchObject({
      fontSizePx: 16,
      fontFamily: "STIX Two Math",
      color: "C00000",
      bold: true,
      italic: true,
    });
  });

  it("keeps wide stacked rows centered and places limits above or below", () => {
    const formula = projectMath(
      {
        equations: [
          [
            {
              eqArr: {
                rows: [[{ text: "short" }], [{ text: "a much wider equation" }]],
              },
            },
            { limitLower: { children: [{ text: "lim" }], limit: [{ text: "x→0" }] } },
            { limitUpper: { children: [{ text: "lim" }], limit: [{ text: "n→∞" }] } },
          ],
        ],
      },
      16,
    );

    expect(formula.parts.every((part) => part.xPx >= 0)).toBe(true);
    const lowerBase = formula.parts.find((part) => part.text === "lim")!;
    const lowerLimit = formula.parts.find((part) => part.text === "x→0")!;
    const upperLimit = formula.parts.find((part) => part.text === "n→∞")!;
    const upperBase = formula.parts.filter((part) => part.text === "lim")[1]!;
    expect(lowerLimit.yPx).toBeGreaterThan(lowerBase.yPx);
    expect(upperLimit.yPx).toBeLessThan(upperBase.yPx);
  });

  it("places pre-scripts before the base and honors delimiter characters", () => {
    const formula = projectMath(
      {
        equations: [
          [
            {
              preSubSuperScript: {
                children: [{ text: "X" }],
                subScript: [{ text: "i" }],
                superScript: [{ text: "j" }],
              },
            },
            {
              roundBrackets: {
                children: [{ text: "x" }],
                properties: { beginCharacter: "[", endCharacter: "]", grow: false },
              },
            },
          ],
        ],
      },
      16,
    );
    const base = formula.parts.find((part) => part.text === "X")!;
    const subscript = formula.parts.find((part) => part.text === "i")!;
    const superscript = formula.parts.find((part) => part.text === "j")!;

    expect(subscript.xPx).toBeLessThan(base.xPx);
    expect(superscript.xPx).toBeLessThan(base.xPx);
    expect(formula.parts.map((part) => part.text)).toContain("[");
    expect(formula.parts.map((part) => part.text)).toContain("]");
  });
});
