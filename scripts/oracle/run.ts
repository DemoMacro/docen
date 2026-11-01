import * as fs from "node:fs";
import * as path from "node:path";
import { fileURLToPath } from "node:url";

import { reviewOraclePair } from "./compare";
import { exportOfficePdf, type OfficeEngineMetadata } from "./office";
import { reviewOraclePackage } from "./package";
import { readStructuredPdf } from "./pdf";
import { readProjectionPdf } from "./projection";
import { loadCorpusSources, type OracleSource } from "./source";
import {
  compareOracleBaseline,
  createOracleBaseline,
  summarizeOracleReports,
  type OracleBaseline,
} from "./summary";
import { coalesceVisualLines } from "./visual-lines";

interface FileReport {
  id: string;
  source: string;
  format: OracleSource["format"];
  decision: "pass" | "oracle-split" | "fail" | "malformed";
  oracleAgreement: number;
  wordVote: boolean;
  wpsVote: boolean;
  wordFailures: string[];
  wpsFailures: string[];
  corpusPackage: string;
  packageStatus?: Exclude<ReturnType<typeof reviewOraclePackage>["status"], "valid">;
  packageReason?: string;
}

const ROOT_DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const SOURCE_ROOT = path.resolve(
  ROOT_DIR,
  process.env.DOCEN_ORACLE_ROOT ?? path.join(".temp", "corpus"),
);
const OUTPUT_ROOT = path.resolve(ROOT_DIR, process.env.DOCEN_ORACLE_OUTPUT ?? ".temp/oracle");
const REPORT_PATH = path.join(OUTPUT_ROOT, "report.json");
const BASELINE_PATH = path.join(path.dirname(fileURLToPath(import.meta.url)), "baseline.json");

function loadOracleBaseline(): OracleBaseline {
  try {
    return JSON.parse(fs.readFileSync(BASELINE_PATH, "utf8")) as OracleBaseline;
  } catch {
    return {};
  }
}

function numberArg(args: readonly string[], name: string): number | undefined {
  const index = args.indexOf(name);
  if (index < 0) return undefined;
  return Number(args[index + 1]);
}

function isSameEngine(left: OfficeEngineMetadata, right: OfficeEngineMetadata): boolean {
  return (
    left.path.replaceAll("\\", "/").toLowerCase() === right.path.replaceAll("\\", "/").toLowerCase()
  );
}

function isExpectedEngine(metadata: OfficeEngineMetadata, engine: "word" | "wps"): boolean {
  const vendor = metadata.path.replaceAll("\\", "/").toLowerCase();
  return engine === "word" ? !vendor.includes("kingsoft") : vendor.includes("kingsoft");
}

async function ensurePdf(
  source: OracleSource,
  outputPath: string,
  engine: "word" | "wps",
  force: boolean,
  retryFailed: boolean,
): Promise<OfficeEngineMetadata | undefined> {
  const metadataPath = `${outputPath}.json`;
  if (!force && fs.existsSync(outputPath) && fs.existsSync(metadataPath)) {
    return JSON.parse(fs.readFileSync(metadataPath, "utf8")) as OfficeEngineMetadata;
  }
  if (!force && !retryFailed && fs.existsSync(`${outputPath}.failed`)) return undefined;
  try {
    const metadata = await exportOfficePdf(source.path, outputPath, engine, { timeoutMs: 60_000 });
    if (!isExpectedEngine(metadata, engine)) {
      process.stderr.write(
        `[oracle] ${source.id} ${engine} export resolved to ${metadata.name} at ${metadata.path}\n`,
      );
      return undefined;
    }
    fs.rmSync(`${outputPath}.failed`, { force: true });
    fs.writeFileSync(metadataPath, `${JSON.stringify(metadata)}\n`);
    return metadata;
  } catch (error) {
    process.stderr.write(
      `[oracle] ${source.id} ${engine} export unavailable: ${
        error instanceof Error ? error.message : String(error)
      }\n`,
    );
    return undefined;
  }
}

async function run(): Promise<void> {
  const args = process.argv.slice(2);
  const generate = args.includes("--generate");
  const force = args.includes("--force");
  const strict = args.includes("--strict");
  const retryFailed = args.includes("--retry-failed");
  const existing = args.includes("--existing");
  const updateBaseline = args.includes("--update-baseline");
  const local = args.includes("--local");
  const limit = numberArg(args, "--limit");
  const id = stringArg(args, "--id");
  const all = loadCorpusSources(SOURCE_ROOT, { allowLocal: local });
  const selected = (limit == null ? all : all.slice(0, Math.max(0, limit))).filter((source) => {
    if (id !== undefined && source.id !== id) return false;
    if (!existing) return true;
    const directory = path.join(OUTPUT_ROOT, source.id);
    return (
      fs.existsSync(path.join(directory, "word.pdf")) &&
      fs.existsSync(path.join(directory, "wps.pdf"))
    );
  });
  const reports: FileReport[] = [];

  for (const [index, source] of selected.entries()) {
    const directory = path.join(OUTPUT_ROOT, source.id);
    const wordPath = path.join(directory, "word.pdf");
    const wpsPath = path.join(directory, "wps.pdf");
    const projectionPath = path.join(directory, "projection.json");
    process.stdout.write(
      `[oracle] ${index + 1}/${selected.length} ${source.id} ${source.format}\n`,
    );
    const packageReview = reviewOraclePackage(
      new Uint8Array(fs.readFileSync(source.path)),
      source.format,
    );
    if (packageReview.status !== "valid") {
      reports.push({
        id: source.id,
        source: path.relative(SOURCE_ROOT, source.path),
        format: source.format,
        decision: "malformed",
        oracleAgreement: 0,
        wordVote: false,
        wpsVote: false,
        wordFailures: [],
        wpsFailures: [],
        corpusPackage: source.corpusPackage,
        packageStatus: packageReview.status,
        packageReason: packageReview.reason,
      });
      continue;
    }
    if (generate) {
      fs.mkdirSync(directory, { recursive: true });
      const wordEngine = await ensurePdf(source, wordPath, "word", force, retryFailed);
      const wpsEngine = await ensurePdf(source, wpsPath, "wps", force, retryFailed);
      if (!wordEngine || !wpsEngine || isSameEngine(wordEngine, wpsEngine)) continue;
      const projection = await readProjectionPdf(
        {
          path: source.path,
          format: source.format,
          bytes: new Uint8Array(fs.readFileSync(source.path)),
        },
        ROOT_DIR,
      );
      fs.writeFileSync(projectionPath, `${JSON.stringify(projection)}\n`);
    }
    if (!fs.existsSync(wordPath) || !fs.existsSync(wpsPath) || !fs.existsSync(projectionPath)) {
      continue;
    }
    const [word, wps] = await Promise.all([
      readStructuredPdf(wordPath).then(coalesceVisualLines),
      readStructuredPdf(wpsPath).then(coalesceVisualLines),
    ]);
    const projection = JSON.parse(fs.readFileSync(projectionPath, "utf8")) as typeof word;
    const review = reviewOraclePair(word, wps, projection);
    reports.push({
      id: source.id,
      source: path.relative(SOURCE_ROOT, source.path),
      format: source.format,
      decision: review.decision,
      oracleAgreement: review.oracleAgreement,
      wordVote: review.wordVote,
      wpsVote: review.wpsVote,
      wordFailures: review.word.failures,
      wpsFailures: review.wps.failures,
      corpusPackage: source.corpusPackage,
    });
  }

  fs.mkdirSync(OUTPUT_ROOT, { recursive: true });
  fs.writeFileSync(REPORT_PATH, `${JSON.stringify({ reports }, null, 2)}\n`);
  const passed = reports.filter((report) => report.decision === "pass").length;
  const split = reports.filter((report) => report.decision === "oracle-split").length;
  const failed = reports.filter((report) => report.decision === "fail").length;
  const malformed = reports.filter((report) => report.decision === "malformed").length;
  const missing = selected.length - reports.length;
  const summary = summarizeOracleReports(selected, reports);
  const nextBaseline = createOracleBaseline(summary);
  const baseline = loadOracleBaseline();
  const baselineFailures = compareOracleBaseline(summary, baseline);
  if (existing && selected.length === 0) {
    process.stderr.write("oracle baseline regression: no matching existing artifacts\n");
    process.exitCode = 1;
  }
  for (const group of summary.groups) {
    console.log(
      `  [${group.corpusPackage}] ${group.format}: ${group.selected} selected, ${group.missing} missing, ${group.pass} pass, ${group.oracleSplit} split, ${group.fail} fail, ${group.malformed} malformed (${group.encrypted} encrypted)`,
    );
  }
  console.log(
    `\noracle gate: ${passed} pass, ${split} oracle-split, ${failed} fail, ${malformed} malformed, ${missing} missing (${reports.length} reviewed)`,
  );
  console.log(`oracle report: ${path.relative(ROOT_DIR, REPORT_PATH)}`);
  if (baselineFailures.length > 0) {
    for (const failure of baselineFailures) console.error(`oracle baseline regression: ${failure}`);
  }
  if (updateBaseline && baselineFailures.length === 0) {
    fs.writeFileSync(BASELINE_PATH, `${JSON.stringify(nextBaseline, null, 2)}\n`);
    console.log(`oracle baseline: ${path.relative(ROOT_DIR, BASELINE_PATH)}`);
  }
  if (failed > 0 || missing > 0 || baselineFailures.length > 0 || (strict && split > 0))
    process.exitCode = 1;
}

function stringArg(args: readonly string[], name: string): string | undefined {
  const index = args.indexOf(name);
  return index >= 0 ? args[index + 1] : undefined;
}

await run();
