// @vitest-environment happy-dom
import { formulaFunctions } from "@office-open/formula";
import { describe, expect, it } from "vitest";

import { filterFormulaFunctions } from "./formula-dialog";

describe("filterFormulaFunctions", () => {
  it("searches names without regard to case", () => {
    expect(filterFormulaFunctions("xlookup", "all").map((entry) => entry.name)).toEqual([
      "XLOOKUP",
    ]);
  });

  it("filters by catalog category and preserves the complete category", () => {
    const financial = filterFormulaFunctions("", "financial");
    expect(financial.length).toBeGreaterThan(0);
    expect(financial.every((entry) => entry.category === "financial")).toBe(true);
    expect(financial.length).toBe(
      formulaFunctions.filter((entry) => entry.category === "financial").length,
    );
  });

  it("returns no unrelated entries for unmatched searches", () => {
    expect(filterFormulaFunctions("no-such-function", "all")).toEqual([]);
  });
});
