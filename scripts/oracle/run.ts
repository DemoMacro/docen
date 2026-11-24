import * as fs from "node:fs";
import * as path from "node:path";
import { fileURLToPath } from "node:url";

import { cacheFingerprint } from "./cache";
import { reviewOraclePair, type DocumentComparison } from "./compare";
import { exportOfficePdfBatch, type OfficeEngineMetadata, type OfficeExportJob } from "./office";
import { reviewOraclePackage } from "./package";
import { readStructuredPdf } from "./pdf";
import { ProjectionRunner, projectionFingerprint } from "./projection";
import { loadCorpusSources, type OracleSource } from "./source";
import {
  compareOracleBaseline,
  summarizeOracleReports,
  updateOracleBaseline,
  type OracleBaseline,
} from "./summary";
import { coalesceVisualLines } from "./visual-lines";

interface FileReport {
  id: string;
  source: string;
  format: OracleSource["format"];
  decision: "pass" | "oracle-split" | "fail" | "malformed" | "encrypted";
  oracleAgreement: number;
  wordVote: boolean;
  wpsVote: boolean;
  wordFailures: string[];
  wpsFailures: string[];
  corpusPackage: string;
  packageStatus?: Exclude<ReturnType<typeof reviewOraclePackage>["status"], "valid"> | "malformed";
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
const DOCUMENT_OPEN_FAILURE = "document-open-failed:-2146822496";
const OFFICE_EXPORT_FAILURE = "office-export-failed:";
const OFFICE_EXPORT_TIMEOUT = "office-export-timeout:";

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

function pdfCacheMatches(
  source: OracleSource,
  sourceBytes: Uint8Array,
  wordPath: string,
  wpsPath: string,
): boolean {
  const sourceOnly = cacheFingerprint(`pdf-v${PDF_CACHE_VERSION}`, [source.format, sourceBytes]);
  const paths = [[wordPath, "word"] as const, [wpsPath, "wps"] as const];

  return paths.every(([outputPath, engine]) => {
    const metadataPath = `${outputPath}.json`;
    const fingerprintPath = `${outputPath}.fingerprint`;
    if (fs.existsSync(`${outputPath}.failed`)) return false;
    if (!fs.existsSync(outputPath) || !fs.existsSync(metadataPath)) return false;

    try {
      const metadata = JSON.parse(fs.readFileSync(metadataPath, "utf8")) as OfficeEngineMetadata;
      if (!isExpectedEngine(metadata, engine)) return false;
      const expected = cacheFingerprint(`pdf-v${PDF_CACHE_VERSION}`, [
        source.format,
        sourceBytes,
        metadata.name,
        metadata.version,
        metadata.vendor,
      ]);
      if (fs.existsSync(fingerprintPath)) {
        const cached = fs.readFileSync(fingerprintPath, "utf8").trim();
        if (cached !== sourceOnly && cached !== expected) return false;
        fs.writeFileSync(fingerprintPath, `${expected}\n`);
        return true;
      }

      fs.writeFileSync(fingerprintPath, `${expected}\n`);
      return true;
    } catch {
      return false;
    }
  });
}

function numberArg(args: readonly string[], name: string): number | undefined {
  const index = args.indexOf(name);
  if (index < 0) return undefined;
  return Number(args[index + 1]);
}

function isSameEngine(left: OfficeEngineMetadata, right: OfficeEngineMetadata): boolean {
  return left.vendor === right.vendor;
}

function isExpectedEngine(metadata: OfficeEngineMetadata, engine: "word" | "wps"): boolean {
  return engine === "word" ? metadata.vendor === "microsoft" : metadata.vendor === "kingsoft";
}

function hasMalformedExport(outputPaths: readonly string[]): boolean {
  return outputPaths.some((outputPath) => {
    try {
      const failure = fs.readFileSync(`${outputPath}.failed`, "utf8");
      return (
        failure.includes(DOCUMENT_OPEN_FAILURE) ||
        failure.includes(OFFICE_EXPORT_FAILURE) ||
        failure.includes(OFFICE_EXPORT_TIMEOUT)
      );
    } catch {
      return false;
    }
  });
}

function isCachedPdf(outputPath: string, engine: "word" | "wps"): boolean {
  const metadataPath = `${outputPath}.json`;
  if (fs.existsSync(`${outputPath}.failed`)) return false;
  if (!fs.existsSync(outputPath) || !fs.existsSync(metadataPath)) return false;
  try {
    const metadata = JSON.parse(fs.readFileSync(metadataPath, "utf8")) as OfficeEngineMetadata;
    return isExpectedEngine(metadata, engine);
  } catch {
    return false;
  }
}

function needsPdfExport(
  outputPath: string,
  engine: "word" | "wps",
  force: boolean,
  retryFailed: boolean,
): boolean {
  if (force) return true;
  if (isCachedPdf(outputPath, engine)) return false;
  if (!retryFailed && fs.existsSync(`${outputPath}.failed`)) return false;
  return true;
}

function resolvePdfMetadata(
  source: OracleSource,
  outputPath: string,
  engine: "word" | "wps",
  exported: ReadonlyMap<string, OfficeEngineMetadata>,
): OfficeEngineMetadata | undefined {
  const metadata = exported.get(outputPath);
  if (!metadata) {
    if (!isCachedPdf(outputPath, engine)) return undefined;
    return JSON.parse(fs.readFileSync(`${outputPath}.json`, "utf8")) as OfficeEngineMetadata;
  }
  if (!isExpectedEngine(metadata, engine)) {
    process.stderr.write(
      `[oracle] ${source.id} ${engine} export resolved to an unexpected ${metadata.name} vendor\n`,
    );
    return undefined;
  }
  fs.rmSync(`${outputPath}.failed`, { force: true });
  fs.writeFileSync(`${outputPath}.json`, `${JSON.stringify(metadata)}\n`);
  return metadata;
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
  const exportedPdfMetadata = new Map<"word" | "wps", ReadonlyMap<string, OfficeEngineMetadata>>();

  const validSources: OracleSource[] = [];
  const wordExportJobs: OfficeExportJob[] = [];
  const wpsExportJobs: OfficeExportJob[] = [];
  for (const source of selected) {
    const sourceBytes = new Uint8Array(fs.readFileSync(source.path));
    const packageReview = reviewOraclePackage(sourceBytes, source.format);
    if (packageReview.status !== "valid") {
      continue;
    }
    validSources.push(source);
  }

  if (validSources.length > 0 && !projectionOnly) {
    for (const source of validSources) {
      const directory = path.join(OUTPUT_ROOT, source.id);
      const wordPath = path.join(directory, "word.pdf");
      const wpsPath = path.join(directory, "wps.pdf");
      if (existing) {
        const sourceBytes = new Uint8Array(fs.readFileSync(source.path));
        if (!pdfCacheMatches(source, sourceBytes, wordPath, wpsPath)) continue;
      }
      if (needsPdfExport(wordPath, "word", force, retryFailed)) {
        wordExportJobs.push({ inputPath: source.path, outputPath: wordPath });
      }
      if (needsPdfExport(wpsPath, "wps", force, retryFailed)) {
        wpsExportJobs.push({ inputPath: source.path, outputPath: wpsPath });
      }
    }
    for (const outputPath of [
      ...wordExportJobs.map((job) => job.outputPath),
      ...wpsExportJobs.map((job) => job.outputPath),
    ]) {
      fs.mkdirSync(path.dirname(outputPath), { recursive: true });
    }
    const wordMetadata = wordExportJobs.length
      ? await exportOfficePdfBatch(wordExportJobs, "word")
      : new Map<string, OfficeEngineMetadata>();
    const wpsMetadata = wpsExportJobs.length
      ? await exportOfficePdfBatch(wpsExportJobs, "wps")
      : new Map<string, OfficeEngineMetadata>();
    exportedPdfMetadata.set("word", wordMetadata);
    exportedPdfMetadata.set("wps", wpsMetadata);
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
        let cachedPdfs = pdfCacheMatches(source, sourceBytes, wordPath, wpsPath);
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
        if (existing && !cachedPdfs) continue;
        if (!existing) {
          process.stdout.write(
            `[oracle] ${index + 1}/${selected.length} ${source.id} ${source.format}\n`,
          );
        }
        if (generate) {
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
          projectionTask?.catch(() => {});
          const wordEngine = resolvePdfMetadata(
            source,
            wordPath,
            "word",
            exportedPdfMetadata.get("word") ?? new Map(),
          );
          const wpsEngine = resolvePdfMetadata(
            source,
            wpsPath,
            "wps",
            exportedPdfMetadata.get("wps") ?? new Map(),
          );
          if (!wordEngine || !wpsEngine || isSameEngine(wordEngine, wpsEngine)) {
            if (projectionOnly) {
              if (projectionTask) {
                try {
                  const projection = await projectionTask;
                  fs.writeFileSync(projectionPath, `${JSON.stringify(projection)}\n`);
                  fs.writeFileSync(fingerprintPath, `${expectedFingerprint}\n`);
                } catch (error) {
                  const projectionError = error instanceof Error ? error.message : String(error);
                  reports.push({
                    id: source.id,
                    source: path.relative(SOURCE_ROOT, source.path),
                    format: source.format,
                    decision: "fail",
                    oracleAgreement: 0,
                    wordVote: false,
                    wpsVote: false,
                    wordFailures: [`projection failed: ${projectionError}`],
                    wpsFailures: [`projection failed: ${projectionError}`],
                    corpusPackage: source.corpusPackage,
                    projectionError,
                  });
                  continue;
                }
              }
              reports.push({
                id: source.id,
                source: path.relative(SOURCE_ROOT, source.path),
                format: source.format,
                decision: "oracle-split",
                oracleAgreement: 0,
                wordVote: false,
                wpsVote: false,
                wordFailures: ["projection-only: cached oracle PDF unavailable"],
                wpsFailures: ["projection-only: cached oracle PDF unavailable"],
                corpusPackage: source.corpusPackage,
              });
              continue;
            }
            if (hasMalformedExport([wordPath, wpsPath])) {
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
                packageStatus: "malformed",
                packageReason: DOCUMENT_OPEN_FAILURE,
                primaryPart:
                  source.format === "docx" ? "word/document.xml" : "ppt/presentation.xml",
              });
            }
            continue;
          }
          cachedPdfs = true;
          if (projectionTask) {
            let projection;
            try {
              projection = await projectionTask;
            } catch (error) {
              const projectionError = error instanceof Error ? error.message : String(error);
              reports.push({
                id: source.id,
                source: path.relative(SOURCE_ROOT, source.path),
                format: source.format,
                decision: "fail",
                oracleAgreement: 0,
                wordVote: false,
                wpsVote: false,
                wordFailures: [`projection failed: ${projectionError}`],
                wpsFailures: [`projection failed: ${projectionError}`],
                corpusPackage: source.corpusPackage,
                projectionError,
              });
              continue;
            }
            fs.writeFileSync(projectionPath, `${JSON.stringify(projection)}\n`);
            fs.writeFileSync(fingerprintPath, `${expectedFingerprint}\n`);
            cachedProjection = true;
          }
        }
        if (!cachedPdfs || !cachedProjection) {
          continue;
        }
        const [word, wps] = await Promise.all([
          withTimeout(readStructuredPdf(wordPath).then(coalesceVisualLines), 30_000, "PDF read"),
          withTimeout(readStructuredPdf(wpsPath).then(coalesceVisualLines), 30_000, "PDF read"),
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
        const message = error instanceof Error ? error.message : String(error);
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
    const projected = reports.filter((report) => report.projectionError === undefined).length;
    console.log(
      `\nprojection-only diagnostic: ${projected} projected, ${reports.length - projected} projection failures`,
    );
    console.log(`oracle report: ${path.relative(ROOT_DIR, reportPath)}`);
    return;
  }
  const passed = reports.filter((report) => report.decision === "pass").length;
  const split = reports.filter((report) => report.decision === "oracle-split").length;
  const failed = reports.filter((report) => report.decision === "fail").length;
  const malformed = reports.filter((report) => report.decision === "malformed").length;
  const encrypted = reports.filter((report) => report.decision === "encrypted").length;
  const missing = selected.length - reports.length;
  const summary = summarizeOracleReports(selected, reports);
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
