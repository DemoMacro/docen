export type OracleDecision = "pass" | "oracle-split" | "fail" | "malformed";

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

function counts(selected: number): OracleCounts {
  return {
    selected,
    reviewed: 0,
    pass: 0,
    oracleSplit: 0,
    fail: 0,
    malformed: 0,
    encrypted: 0,
    missing: 0,
  };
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
    if (!group) continue;
    group.reviewed += 1;
    group[report.decision === "oracle-split" ? "oracleSplit" : report.decision] += 1;
    if (report.decision === "malformed" && report.packageStatus === "encrypted") {
      group.encrypted += 1;
    }
  }

  const total = counts(selected.length);
  for (const group of groups.values()) {
    total.reviewed += group.reviewed;
    total.pass += group.pass;
    total.oracleSplit += group.oracleSplit;
    total.fail += group.fail;
    total.malformed += group.malformed;
    total.encrypted += group.encrypted;
  }
  total.missing = selected.length - reports.length;

  return {
    total,
    groups: [...groups.values()].sort(
      (left, right) =>
        left.corpusPackage.localeCompare(right.corpusPackage) ||
        left.format.localeCompare(right.format),
    ),
  };
}
