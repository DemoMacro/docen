import * as fs from "node:fs";
import * as path from "node:path";
import { fileURLToPath } from "node:url";

import { cacheFingerprint } from "./cache";
import { reviewOraclePair, type DocumentComparison } from "./compare";
import {
  exportOfficePdfBatch,
  readOfficeExportFailure,
  sanitizeOfficeExportError,
  type OfficeEngine,
  type OfficeEngineMetadata,
  type OfficeExportJob,
} from "./office";
import { reviewOraclePackage } from "./package";
import { readStructuredPdf } from "./pdf";
import { ProjectionRunner, projectionFingerprint } from "./projection";
import { loadCorpusSources, type OracleFormat, type OracleSource } from "./source";
import {
  compareOracleBaseline,
  summarizeOracleReports,
  updateOracleBaseline,
  type OracleBaseline,
  type OracleDecision,
} from "./summary";
import { coalesceVisualLines } from "./visual-lines";

interface FileReport {
  id: string;
  source: string;
  format: OracleSource["format"];
  decision: OracleDecision;
  oracleAgreement: number;
  wordVote: boolean;
  wpsVote: boolean;
  wordFailures: string[];
  wpsFailures: string[];
  corpusPackage: string;
  packageStatus?: Exclude<ReturnType<typeof reviewOraclePackage>["status"], "valid">;
  packageReason?: string;
  primaryPart?: string;
  projectionError?: string;
  wordComparison?: DocumentComparison;
  wpsComparison?: DocumentComparison;
}

const ROOT_DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const SOURCE_ROOT = path.resolve(
  ROOT_DIR,
  process.env.DOCEN_ORACLE_ROOT ?? path.join(".temp", "corpus"),
);
const OUTPUT_ROOT = path.resolve(ROOT_DIR, process.env.DOCEN_ORACLE_OUTPUT ?? ".temp/oracle");
const REPORT_PATH = path.join(OUTPUT_ROOT, "report.json");
const BASELINE_PATH = path.join(path.dirname(fileURLToPath(import.meta.url)), "baseline.json");

const PDF_CACHE_VERSION = "2";

function loadOracleBaseline(): OracleBaseline {
  try {
    return JSON.parse(fs.readFileSync(BASELINE_PATH, "utf8")) as OracleBaseline;
  } catch {
    return {};
  }
}

function projectionCacheMatches(
  projectionPath: string,
  fingerprintPath: string,
  expected: string,
): boolean {
  if (!fs.existsSync(projectionPath) || !fs.existsSync(fingerprintPath)) return false;
  try {
    return fs.readFileSync(fingerprintPath, "utf8").trim() === expected;
  } catch {
    return false;
  }
}

function pdfFingerprint(
  format: OracleSource["format"],
  sourceBytes: Uint8Array,
  metadata: OfficeEngineMetadata,
): string {
  return cacheFingerprint(`pdf-v${PDF_CACHE_VERSION}`, [
    format,
    sourceBytes,
    metadata.name,
    metadata.version,
    metadata.vendor,
  ]);
}

function numberArg(args: readonly string[], name: string): number | undefined {
  const index = args.indexOf(name);
  if (index < 0) return undefined;
  return Number(args[index + 1]);
}

function isExpectedEngine(metadata: OfficeEngineMetadata, engine: OfficeEngine): boolean {
  return engine === "word" ? metadata.vendor === "microsoft" : metadata.vendor === "kingsoft";
}

function isCachedPdf(
  outputPath: string,
  engine: OfficeEngine,
  format: OracleSource["format"],
  sourceBytes: Uint8Array,
): boolean {
  if (fs.existsSync(`${outputPath}.failed`)) return false;
  if (!fs.existsSync(outputPath)) return false;
  try {
    const metadata = JSON.parse(
      fs.readFileSync(`${outputPath}.json`, "utf8"),
    ) as OfficeEngineMetadata;
    if (!isExpectedEngine(metadata, engine)) return false;
    const cached = fs.readFileSync(`${outputPath}.fingerprint`, "utf8").trim();
    return cached === pdfFingerprint(format, sourceBytes, metadata);
  } catch {
    return false;
  }
}

function resolvePdfFailure(
  source: OracleSource,
  sourceBytes: Uint8Array,
  outputPath: string,
  engine: OfficeEngine,
  metadata: OfficeEngineMetadata | undefined,
): string | undefined {
  if (!metadata) {
    if (isCachedPdf(outputPath, engine, source.format, sourceBytes)) return undefined;
    return readOfficeExportFailure(outputPath);
  }
  if (!isExpectedEngine(metadata, engine)) return "office-export-unexpected-vendor";
  if (!fs.existsSync(outputPath)) return "office-export-missing-pdf";
  fs.rmSync(`${outputPath}.failed`, { force: true });
  fs.writeFileSync(`${outputPath}.json`, `${JSON.stringify(metadata)}\n`);
  fs.writeFileSync(
    `${outputPath}.fingerprint`,
    `${pdfFingerprint(source.format, sourceBytes, metadata)}\n`,
  );
  return undefined;
}

async function withTimeout<T>(promise: Promise<T>, ms: number, label: string): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    return await Promise.race([
      promise,
      new Promise<never>((_, reject) => {
        timer = setTimeout(() => reject(new Error(`${label} timeout: ${ms}ms`)), ms);
      }),
    ]);
  } finally {
    clearTimeout(timer);
  }
}

async function readOfficePdf(
  path: string,
  format: OracleFormat,
): ReturnType<typeof readStructuredPdf> {
  const pdf = await withTimeout(readStructuredPdf(path), 30_000, "PDF read");
  return format === "docx" ? coalesceVisualLines(pdf) : pdf;
}

async function run(): Promise<void> {
  const args = process.argv.slice(2);
  const generate = args.includes("--generate") || args.includes("--projection-only");
  const force = args.includes("--force");
  const strict = args.includes("--strict");
  const retryFailed = args.includes("--retry-failed");
  const existing = args.includes("--existing");
  const projectionOnly = args.includes("--projection-only");
  const updateBaseline = args.includes("--update-baseline");
  const local = args.includes("--local");
  const only = stringArg(args, "--only");
  const formatArg = stringArg(args, "--format");
  if (formatArg !== undefined && formatArg !== "docx" && formatArg !== "pptx") {
    process.stderr.write(`unknown oracle format "${formatArg}" — formats: docx, pptx\n`);
    process.exitCode = 1;
    return;
  }
  const reportFlagIndex = args.indexOf("--report-json");
  const reportPath =
    reportFlagIndex >= 0
      ? path.resolve(ROOT_DIR, args[reportFlagIndex + 1] ?? REPORT_PATH)
      : REPORT_PATH;
  const limit = numberArg(args, "--limit");
  const offset = numberArg(args, "--offset") ?? 0;
  const id = stringArg(args, "--id");
  if (updateBaseline && (local || limit != null || id !== undefined)) {
    process.stderr.write(
      "oracle baseline updates require a full canonical run; omit --local, --limit, and --id\n",
    );
    process.exitCode = 1;
    return;
  }
  const all = loadCorpusSources(SOURCE_ROOT, { allowLocal: local, only });
  const scoped = all.filter((source) => formatArg === undefined || source.format === formatArg);
  const identified = id === undefined ? scoped : scoped.filter((source) => source.id === id);
  const selected =
    limit == null ? identified : identified.slice(offset, offset + Math.max(0, limit));
  const reports: FileReport[] = [];
  let projections: ProjectionRunner | undefined;
  let wordMetadata: ReadonlyMap<string, OfficeEngineMetadata> = new Map();
  let wpsMetadata: ReadonlyMap<string, OfficeEngineMetadata> = new Map();

  if (!projectionOnly && !existing) {
    const jobs: Record<OfficeEngine, OfficeExportJob[]> = { word: [], wps: [] };
    for (const source of selected) {
      const sourceBytes = new Uint8Array(fs.readFileSync(source.path));
      if (reviewOraclePackage(sourceBytes, source.format).status !== "valid") continue;
      for (const engine of ["word", "wps"] as const) {
        const outputPath = path.join(OUTPUT_ROOT, source.id, `${engine}.pdf`);
        if (!force && isCachedPdf(outputPath, engine, source.format, sourceBytes)) continue;
        if (!force && !retryFailed && fs.existsSync(`${outputPath}.failed`)) continue;
        fs.mkdirSync(path.dirname(outputPath), { recursive: true });
        jobs[engine].push({ inputPath: source.path, outputPath });
      }
    }
    wordMetadata = await exportOfficePdfBatch(jobs.word, "word");
    wpsMetadata = await exportOfficePdfBatch(jobs.wps, "wps");
  }
  try {
    for (const [index, source] of selected.entries()) {
      try {
        const directory = path.join(OUTPUT_ROOT, source.id);
        const wordPath = path.join(directory, "word.pdf");
        const wpsPath = path.join(directory, "wps.pdf");
        const projectionPath = path.join(directory, "projection.json");
        const fingerprintPath = `${projectionPath}.fingerprint`;
        const sourceBytes = new Uint8Array(fs.readFileSync(source.path));
        const expectedFingerprint = projectionFingerprint(source.format, sourceBytes);
        let cachedProjection = projectionCacheMatches(
          projectionPath,
          fingerprintPath,
          expectedFingerprint,
        );
        const packageReview = reviewOraclePackage(sourceBytes, source.format);
        if (packageReview.status !== "valid") {
          reports.push({
            id: source.id,
            source: path.relative(SOURCE_ROOT, source.path),
            format: source.format,
            decision: packageReview.status === "encrypted" ? "encrypted" : "malformed",
            oracleAgreement: 0,
            wordVote: false,
            wpsVote: false,
            wordFailures: [],
            wpsFailures: [],
            corpusPackage: source.corpusPackage,
            packageStatus: packageReview.status,
            packageReason: packageReview.reason,
            primaryPart: packageReview.primaryPart,
          });
          continue;
        }
        const wordFailure = projectionOnly
          ? undefined
          : resolvePdfFailure(source, sourceBytes, wordPath, "word", wordMetadata.get(wordPath));
        const wpsFailure = projectionOnly
          ? undefined
          : resolvePdfFailure(source, sourceBytes, wpsPath, "wps", wpsMetadata.get(wpsPath));
        if (!existing) {
          process.stdout.write(
            `[oracle] ${index + 1}/${selected.length} ${source.id} ${source.format}\n`,
          );
        }
        if (generate && (!existing || (!wordFailure && !wpsFailure))) {
          fs.mkdirSync(directory, { recursive: true });
          if (!cachedProjection) {
            projections ??= await ProjectionRunner.start(ROOT_DIR);
          }
          const projectionTask = cachedProjection
            ? undefined
            : projections!.read({
                path: source.path,
                format: source.format,
                bytes: sourceBytes,
              });
          if (projectionTask) {
            try {
              const projection = await projectionTask;
              fs.writeFileSync(projectionPath, `${JSON.stringify(projection)}\n`);
              fs.writeFileSync(fingerprintPath, `${expectedFingerprint}\n`);
              cachedProjection = true;
            } catch (error) {
              const projectionError = sanitizeOfficeExportError(error);
              reports.push({
                id: source.id,
                source: path.relative(SOURCE_ROOT, source.path),
                format: source.format,
                decision: "fail",
                oracleAgreement: 0,
                wordVote: false,
                wpsVote: false,
                wordFailures: wordFailure ? [wordFailure] : [],
                wpsFailures: wpsFailure ? [wpsFailure] : [],
                corpusPackage: source.corpusPackage,
                projectionError,
              });
              continue;
            }
          }
          if (projectionOnly) {
            reports.push({
              id: source.id,
              source: path.relative(SOURCE_ROOT, source.path),
              format: source.format,
              decision: "projected",
              oracleAgreement: 0,
              wordVote: false,
              wpsVote: false,
              wordFailures: [],
              wpsFailures: [],
              corpusPackage: source.corpusPackage,
            });
            continue;
          }
        }
        if (wordFailure || wpsFailure || !cachedProjection) {
          reports.push({
            id: source.id,
            source: path.relative(SOURCE_ROOT, source.path),
            format: source.format,
            decision: "missing",
            oracleAgreement: 0,
            wordVote: false,
            wpsVote: false,
            wordFailures: wordFailure ? [wordFailure] : [],
            wpsFailures: wpsFailure ? [wpsFailure] : [],
            corpusPackage: source.corpusPackage,
            primaryPart: packageReview.primaryPart,
            projectionError: cachedProjection ? undefined : "projection artifact missing or stale",
          });
          continue;
        }
        const [word, wps] = await Promise.all([
          readOfficePdf(wordPath, source.format),
          readOfficePdf(wpsPath, source.format),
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
          wordComparison: review.word,
          wpsComparison: review.wps,
        });
      } catch (error) {
        const message = sanitizeOfficeExportError(error);
        process.stderr.write(`[oracle] ${source.id} unexpected error: ${message}\n`);
        if (message.startsWith("projection error:") || message.startsWith("projection crashed:")) {
          await projections?.close().catch(() => {});
          projections = undefined;
        }
        reports.push({
          id: source.id,
          source: path.relative(SOURCE_ROOT, source.path),
          format: source.format,
          decision: "fail",
          oracleAgreement: 0,
          wordVote: false,
          wpsVote: false,
          wordFailures: [`unexpected error: ${message}`],
          wpsFailures: [`unexpected error: ${message}`],
          corpusPackage: source.corpusPackage,
        });
      }
    }
  } finally {
    await projections?.close();
  }
  fs.mkdirSync(OUTPUT_ROOT, { recursive: true });
  fs.mkdirSync(path.dirname(reportPath), { recursive: true });
  fs.writeFileSync(reportPath, `${JSON.stringify({ reports }, null, 2)}\n`);
  if (projectionOnly) {
    const { projected, fail, encrypted, malformed } = summarizeOracleReports(
      selected,
      reports,
    ).total;
    console.log(
      `\nprojection-only diagnostic: ${projected} projected, ${fail} failed, ${encrypted} encrypted, ${malformed} malformed`,
    );
    console.log(`oracle report: ${path.relative(ROOT_DIR, reportPath)}`);
    return;
  }
  const passed = reports.filter((report) => report.decision === "pass").length;
  const split = reports.filter((report) => report.decision === "oracle-split").length;
  const failed = reports.filter((report) => report.decision === "fail").length;
  const malformed = reports.filter((report) => report.decision === "malformed").length;
  const encrypted = reports.filter((report) => report.decision === "encrypted").length;
  const summary = summarizeOracleReports(selected, reports);
  const missing = summary.total.missing;
  const baseline = loadOracleBaseline();
  const nextBaseline = updateOracleBaseline(baseline, summary);
  const isCompleteCorpusRun =
    !local &&
    only === undefined &&
    formatArg === undefined &&
    id === undefined &&
    limit === undefined &&
    offset === 0 &&
    selected.length === all.length &&
    missing === 0;
  const baselineFailures = isCompleteCorpusRun ? compareOracleBaseline(summary, baseline) : [];
  if (existing && selected.length === 0) {
    process.stderr.write("oracle baseline regression: no matching existing artifacts\n");
    process.exitCode = 1;
  }
  for (const group of summary.groups) {
    console.log(
      `  [${group.corpusPackage}] ${group.format}: ${group.selected} selected, ${group.missing} missing, ${group.pass} pass, ${group.oracleSplit} split, ${group.fail} fail, ${group.malformed} malformed, ${group.encrypted} encrypted skipped`,
    );
  }
  console.log(
    `\noracle gate: ${passed} pass, ${split} oracle-split, ${failed} fail, ${malformed} malformed, ${encrypted} encrypted skipped, ${missing} missing (${summary.total.reviewed} reviewed)`,
  );
  console.log(`oracle report: ${path.relative(ROOT_DIR, reportPath)}`);
  if (baselineFailures.length > 0) {
    for (const failure of baselineFailures) console.error(`oracle baseline regression: ${failure}`);
  }
  if (updateBaseline && missing === 0 && baselineFailures.length === 0) {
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
