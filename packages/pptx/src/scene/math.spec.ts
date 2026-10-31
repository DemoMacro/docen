import type { LayoutTextStyle } from "@docen/layout";
import { describe, expect, it } from "vitest";

import { mathInline } from "./math";

describe("mathInline", () => {
  it("projects runs and fractions as positioned text parts", () => {
    const style: LayoutTextStyle = { family: "Cambria Math", sizePx: 24 };
    const formula = mathInline(
      [
        '<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">',
        "<m:oMath><m:r><m:t>a</m:t></m:r><m:r><m:t>=</m:t></m:r>",
        "<m:f><m:num><m:r><m:t>b</m:t></m:r></m:num><m:den><m:r><m:t>c</m:t></m:r></m:den></m:f></m:oMath>",
        "</m:oMathPara>",
      ].join(""),
      style,
    );

    expect(formula.kind).toBe("math");
    expect(formula.parts?.map((part) => part.text)).toEqual(["a", "=", "b", "c"]);
    expect(formula.parts?.[0]?.yPx).toBe(formula.parts?.[1]?.yPx);
    expect(formula.parts?.[2]?.yPx).toBeLessThan(formula.parts?.[1]?.yPx ?? 0);
    expect(formula.parts?.[3]?.yPx).toBeGreaterThan(formula.parts?.[1]?.yPx ?? 0);
  });
});
