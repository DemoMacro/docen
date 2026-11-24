import { expect, it } from "vitest";

import { builtInNumberFormat, formatCellValue } from "./number-format";

it("preserves spreadsheet display precision, literals and negative sections", () => {
  expect(formatCellValue(1.25, builtInNumberFormat(0))).toBe("1.25");
  expect(formatCellValue(-1250.5, "$#,##0.00;($#,##0.00)")).toBe("($1,250.50)");
  expect(formatCellValue(0.125, "# ?/?").trim()).toBe("1/8");
  expect(formatCellValue(true)).toBe("TRUE");
  expect(formatCellValue(new Date(NaN))).toBe("#VALUE!");
});

it("distinguishes months, minutes, elapsed time and both workbook date systems", () => {
  expect(formatCellValue(60, "yyyy-mm-dd")).toBe("1900-02-29");
  expect(formatCellValue(0, "yyyy-mm-dd", true)).toBe("1904-01-01");
  expect(formatCellValue(1.25, "[h]:mm")).toBe("30:00");
  const date = new Date("2024-11-02T21:04:00Z");
  for (const date1904 of [true, false])
    expect(formatCellValue(date, "yyyy-mm-dd hh:mm", date1904)).toBe("2024-11-02 21:04");
});
