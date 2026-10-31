import { describe, expect, it } from "vitest";

import { summarizeOracleReports } from "./summary";

describe("oracle report summary", () => {
  it("aggregates selected files by corpus package and format", () => {
    const selected = [
      { format: "docx", corpusPackage: "first" },
      { format: "docx", corpusPackage: "first" },
      { format: "pptx", corpusPackage: "first" },
      { format: "docx", corpusPackage: "second" },
    ] as const;
    const reports = [
      { decision: "pass", format: "docx", corpusPackage: "first" },
      { decision: "oracle-split", format: "docx", corpusPackage: "first" },
      { decision: "fail", format: "pptx", corpusPackage: "first" },
      {
        decision: "malformed",
        format: "docx",
        corpusPackage: "second",
        packageStatus: "encrypted",
      },
    ] as const;

    const summary = summarizeOracleReports(selected, reports);
    expect(summary.total).toMatchObject({
      selected: 4,
      reviewed: 4,
      pass: 1,
      oracleSplit: 1,
      fail: 1,
      malformed: 1,
      encrypted: 1,
      missing: 0,
    });
    expect(
      summary.groups.map(({ corpusPackage, format, pass, selected: count }) => ({
        corpusPackage,
        format,
        pass,
        selected: count,
      })),
    ).toEqual([
      { corpusPackage: "first", format: "docx", pass: 1, selected: 2 },
      { corpusPackage: "first", format: "pptx", pass: 0, selected: 1 },
      { corpusPackage: "second", format: "docx", pass: 0, selected: 1 },
    ]);
  });
});
