// @vitest-environment happy-dom
import { formulaFunctions } from "@office-open/formula";
import { describe, expect, it } from "vitest";

import { filterFormulaFunctions, formulaFunctionResults } from "./formula-dialog";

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

  it("makes the full catalog reachable in bounded pages", () => {
    const firstPage = formulaFunctionResults("", "all", 50);
    const secondPage = formulaFunctionResults("", "all", firstPage.entries.length + 50);
    expect(firstPage.entries.length).toBe(50);
    expect(secondPage.entries.length).toBe(100);
    expect(firstPage.total).toBe(formulaFunctions.length);
    expect(secondPage.entries[50]?.name).not.toBe(firstPage.entries.at(-1)?.name);

    let offset = 0;
    const names: string[] = [];
    while (offset < firstPage.total) {
      const results = formulaFunctionResults("", "all", offset + 50);
      names.push(...results.entries.slice(offset).map((entry) => entry.name));
      offset = results.entries.length;
    }
    expect(names).toEqual(filterFormulaFunctions("", "all").map((entry) => entry.name));
  });

  it("resets bounded browsing for category-filtered results", () => {
    const page = formulaFunctionResults("", "financial", 50);
    expect(page.entries.every((entry) => entry.category === "financial")).toBe(true);
    expect(page.total).toBe(
      formulaFunctions.filter((entry) => entry.category === "financial").length,
    );
  });
});
