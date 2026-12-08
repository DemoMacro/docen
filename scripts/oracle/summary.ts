export type OracleDecision =
  | "pass"
  | "oracle-split"
  | "fail"
  | "malformed"
  | "encrypted"
  | "projected"
  | "missing";

export interface SummarySource {
  format: "docx" | "pptx";
  corpusPackage: string;
}

export interface SummaryReport {
  decision: OracleDecision;
  format: SummarySource["format"];
  corpusPackage: string;
  packageStatus?: string;
}

export interface OracleCounts {
  selected: number;
  reviewed: number;
  projected: number;
  pass: number;
  oracleSplit: number;
  fail: number;
  malformed: number;
  encrypted: number;
  missing: number;
}

export interface OracleGroup extends OracleCounts {
  corpusPackage: string;
  format: SummarySource["format"];
}

export interface OracleSummary {
  total: OracleCounts;
  groups: OracleGroup[];
}

export interface OracleBaselineCounts {
  pass: number;
  oracleSplit: number;
  fail: number;
  malformed: number;
  missing: number;
}

export type OracleBaseline = Record<
  string,
  Partial<Record<SummarySource["format"], OracleBaselineCounts>>
>;

function counts(selected: number): OracleCounts {
  return {
    selected,
    reviewed: 0,
    projected: 0,
    pass: 0,
    oracleSplit: 0,
    fail: 0,
    malformed: 0,
    encrypted: 0,
    missing: 0,
  };
}

export function createOracleBaseline(summary: OracleSummary): OracleBaseline {
  const baseline: OracleBaseline = {};
  for (const group of summary.groups) {
    baseline[group.corpusPackage] ??= {};
    baseline[group.corpusPackage]![group.format] = {
      pass: group.pass,
      oracleSplit: group.oracleSplit,
      fail: group.fail,
      malformed: group.malformed,
      missing: group.missing,
    };
  }
  return baseline;
}

export function updateOracleBaseline(
  baseline: OracleBaseline,
  summary: OracleSummary,
): OracleBaseline {
  const next = structuredClone(baseline);
  for (const group of summary.groups) {
    next[group.corpusPackage] ??= {};
    next[group.corpusPackage]![group.format] = {
      pass: group.pass,
      oracleSplit: group.oracleSplit,
      fail: group.fail,
      malformed: group.malformed,
      missing: group.missing,
    };
  }
  return next;
}

export function compareOracleBaseline(summary: OracleSummary, baseline: OracleBaseline): string[] {
  const failures: string[] = [];
  for (const group of summary.groups) {
    const expected = baseline[group.corpusPackage]?.[group.format];
    if (!expected) continue;
    const current: OracleBaselineCounts = {
      pass: group.pass,
      oracleSplit: group.oracleSplit,
      fail: group.fail,
      malformed: group.malformed,
      missing: group.missing,
    };
    if (
      current.pass < expected.pass ||
      current.fail > expected.fail ||
      current.malformed > expected.malformed
    ) {
      failures.push(
        `${group.corpusPackage}/${group.format} baseline (${expected.pass} pass, ${expected.fail} fail, ${expected.malformed} malformed, ${expected.missing} missing) -> (${current.pass} pass, ${current.fail} fail, ${current.malformed} malformed, ${current.missing} missing)`,
      );
    }
  }
  return failures;
}

export function summarizeOracleReports(
  selected: readonly SummarySource[],
  reports: readonly SummaryReport[],
): OracleSummary {
  const groups = new Map<string, OracleGroup>();
  for (const source of selected) {
    const key = `${source.corpusPackage}\0${source.format}`;
    const group = groups.get(key) ?? {
      ...counts(0),
      corpusPackage: source.corpusPackage,
      format: source.format,
    };
    group.selected += 1;
    groups.set(key, group);
  }

  for (const report of reports) {
    const key = `${report.corpusPackage}\0${report.format}`;
    const group = groups.get(key);
    if (!group || report.decision === "missing") continue;
    if (report.decision === "encrypted") {
      group.encrypted += 1;
    } else if (report.decision === "projected") {
      group.projected++;
    } else {
      group.reviewed += 1;
      group[report.decision === "oracle-split" ? "oracleSplit" : report.decision] += 1;
    }
  }

  for (const group of groups.values()) {
    group.missing = group.selected - group.reviewed - group.encrypted;
  }

  const total = counts(selected.length);
  for (const group of groups.values()) {
    total.reviewed += group.reviewed;
    total.projected += group.projected;
    total.pass += group.pass;
    total.oracleSplit += group.oracleSplit;
    total.fail += group.fail;
    total.malformed += group.malformed;
    total.encrypted += group.encrypted;
  }
  total.missing = selected.length - total.reviewed - total.encrypted;

  return {
    total,
    groups: [...groups.values()].sort(
      (left, right) =>
        left.corpusPackage.localeCompare(right.corpusPackage) ||
        left.format.localeCompare(right.format),
    ),
  };
}
