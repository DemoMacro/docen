import { describe, expect, it } from "vitest";

import {
  compareOracleBaseline,
  createOracleBaseline,
  summarizeOracleReports,
  updateOracleBaseline,
} from "./summary";

describe("oracle report summary", () => {
  it("counts a browser projection separately from desktop comparisons", () => {
    const sample = { format: "pptx", corpusPackage: "sample" } as const;
    const summary = summarizeOracleReports(
      [sample, sample],
      [
        { ...sample, decision: "projected" },
        { ...sample, decision: "encrypted" },
      ],
    );
    expect(summary.total).toMatchObject({
      projected: 1,
      encrypted: 1,
      pass: 0,
      oracleSplit: 0,
      reviewed: 0,
      missing: 1,
    });
  });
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
        decision: "encrypted",
        format: "docx",
        corpusPackage: "second",
        packageStatus: "encrypted",
      },
    ] as const;

    const summary = summarizeOracleReports(selected, reports);
    expect(summary.total).toMatchObject({
      selected: 4,
      reviewed: 3,
      pass: 1,
      oracleSplit: 1,
      fail: 1,
      malformed: 0,
      encrypted: 1,
      missing: 0,
    });
    expect(summary.groups[2]).toMatchObject({
      selected: 1,
      reviewed: 0,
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

  it("keeps per-group missing coverage visible", () => {
    const summary = summarizeOracleReports(
      [
        { format: "docx", corpusPackage: "sample" },
        { format: "docx", corpusPackage: "sample" },
      ],
      [{ decision: "pass", format: "docx", corpusPackage: "sample" }],
    );

    expect(summary.groups[0]).toMatchObject({ selected: 2, reviewed: 1, missing: 1 });
  });

  it("does not count a reported missing desktop vote as a reviewed package", () => {
    const sample = { format: "pptx", corpusPackage: "sample" } as const;

    expect(
      summarizeOracleReports([sample], [{ ...sample, decision: "missing" }]).total,
    ).toMatchObject({
      selected: 1,
      reviewed: 0,
      malformed: 0,
      missing: 1,
    });
  });

  it("detects oracle regressions without rejecting improvements", () => {
    const selected = [
      { format: "docx", corpusPackage: "sample" },
      { format: "docx", corpusPackage: "sample" },
    ] as const;
    const reports = [
      { decision: "pass", format: "docx", corpusPackage: "sample" },
      { decision: "fail", format: "docx", corpusPackage: "sample" },
    ] as const;
    const baseline = createOracleBaseline(summarizeOracleReports(selected, reports));
    const improved = summarizeOracleReports(selected, [
      { decision: "pass", format: "docx", corpusPackage: "sample" },
      { decision: "pass", format: "docx", corpusPackage: "sample" },
    ]);
    const regressed = summarizeOracleReports(selected, [
      { decision: "fail", format: "docx", corpusPackage: "sample" },
      { decision: "fail", format: "docx", corpusPackage: "sample" },
    ]);

    expect(compareOracleBaseline(improved, baseline)).toEqual([]);
    expect(compareOracleBaseline(regressed, baseline)).toEqual([
      "sample/docx baseline (1 pass, 1 fail, 0 malformed, 0 missing) -> (0 pass, 2 fail, 0 malformed, 0 missing)",
    ]);
  });

  it("keeps every format when one package has multiple families", () => {
    const summary = summarizeOracleReports(
      [
        { format: "docx", corpusPackage: "sample" },
        { format: "pptx", corpusPackage: "sample" },
      ],
      [
        { decision: "pass", format: "docx", corpusPackage: "sample" },
        { decision: "pass", format: "pptx", corpusPackage: "sample" },
      ],
    );

    expect(createOracleBaseline(summary)).toEqual({
      sample: {
        docx: expect.objectContaining({ pass: 1 }),
        pptx: expect.objectContaining({ pass: 1 }),
      },
    });
  });

  it("merges scoped summaries without dropping other baseline groups", () => {
    const full = createOracleBaseline(
      summarizeOracleReports(
        [
          { format: "docx", corpusPackage: "sample" },
          { format: "pptx", corpusPackage: "sample" },
        ],
        [
          { decision: "pass", format: "docx", corpusPackage: "sample" },
          { decision: "pass", format: "pptx", corpusPackage: "sample" },
        ],
      ),
    );
    const scoped = summarizeOracleReports(
      [{ format: "docx", corpusPackage: "sample" }],
      [{ decision: "fail", format: "docx", corpusPackage: "sample" }],
    );

    expect(updateOracleBaseline(full, scoped)).toMatchObject({
      sample: {
        docx: { pass: 0, fail: 1 },
        pptx: { pass: 1, fail: 0 },
      },
    });
  });

  it("lets partial artifact runs fail completeness without reporting baseline regressions", () => {
    const baseline = createOracleBaseline(
      summarizeOracleReports(
        [{ format: "docx", corpusPackage: "sample" }],
        [{ decision: "pass", format: "docx", corpusPackage: "sample" }],
      ),
    );
    const partial = summarizeOracleReports(
      [
        { format: "docx", corpusPackage: "sample" },
        { format: "docx", corpusPackage: "sample" },
      ],
      [{ decision: "pass", format: "docx", corpusPackage: "sample" }],
    );

    expect(partial.total.missing).toBe(1);
    expect(compareOracleBaseline(partial, baseline)).toEqual([]);
  });
});
