import { createHash } from "node:crypto";
import * as fs from "node:fs";
import * as path from "node:path";
import { fileURLToPath } from "node:url";

import { reviewOraclePair } from "./compare";
import { exportOfficePdf, type OfficeEngineMetadata } from "./office";
import { reviewOraclePackage } from "./package";
import { readStructuredPdf } from "./pdf";
import { readProjectionPdf } from "./projection";

interface Source {
  path: string;
  format: "docx" | "pptx";
  id: string;
}

interface FileReport {
  id: string;
  source: string;
  format: Source["format"];
  decision: "pass" | "oracle-split" | "fail" | "malformed";
  oracleAgreement: number;
  wordVote: boolean;
  wpsVote: boolean;
  wordFailures: string[];
  wpsFailures: string[];
  packageStatus?: Exclude<ReturnType<typeof reviewOraclePackage>["status"], "valid">;
  packageReason?: string;
}

const ROOT_DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const SOURCE_ROOT = path.resolve(
  ROOT_DIR,
  process.env.DOCEN_ORACLE_ROOT ?? path.join(".temp", "oracle-corpus"),
);
const OUTPUT_ROOT = path.resolve(ROOT_DIR, process.env.DOCEN_ORACLE_OUTPUT ?? ".temp/oracle");
const REPORT_PATH = path.join(OUTPUT_ROOT, "report.json");

function sources(root: string, out: Source[] = []): Source[] {
  let entries: fs.Dirent[];
  try {
    entries = fs.readdirSync(root, { withFileTypes: true });
  } catch {
    return out;
  }
  for (const entry of entries) {
    const item = path.join(root, entry.name);
    if (entry.isDirectory()) {
      if (entry.name !== ".git" && entry.name !== "node_modules") sources(item, out);
      continue;
    }
    const extension = path.extname(entry.name).toLowerCase();
    if (extension !== ".docx" && extension !== ".pptx") continue;
    const id = createHash("sha256").update(fs.readFileSync(item)).digest("hex").slice(0, 16);
    out.push({ path: item, format: extension.slice(1) as Source["format"], id });
  }
  return out;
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
  source: Source,
  outputPath: string,
  engine: "word" | "wps",
  force: boolean,
): Promise<OfficeEngineMetadata | undefined> {
  const metadataPath = `${outputPath}.json`;
  if (!force && fs.existsSync(`${outputPath}.failed`)) return undefined;
  if (!force && fs.existsSync(outputPath) && fs.existsSync(metadataPath)) {
    return JSON.parse(fs.readFileSync(metadataPath, "utf8")) as OfficeEngineMetadata;
  }
  try {
    const metadata = await exportOfficePdf(source.path, outputPath, engine, { timeoutMs: 60_000 });
    if (!isExpectedEngine(metadata, engine)) {
      process.stderr.write(
        `[oracle] ${source.id} ${engine} export resolved to ${metadata.name} at ${metadata.path}\n`,
      );
      return undefined;
    }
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
  const limit = numberArg(args, "--limit");
  const all = sources(SOURCE_ROOT);
  const selected = limit == null ? all : all.slice(0, Math.max(0, limit));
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
        packageStatus: packageReview.status,
        packageReason: packageReview.reason,
      });
      continue;
    }
    if (generate) {
      fs.mkdirSync(directory, { recursive: true });
      const wordEngine = await ensurePdf(source, wordPath, "word", force);
      const wpsEngine = await ensurePdf(source, wpsPath, "wps", force);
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
      readStructuredPdf(wordPath),
      readStructuredPdf(wpsPath),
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
    });
  }

  fs.mkdirSync(OUTPUT_ROOT, { recursive: true });
  fs.writeFileSync(REPORT_PATH, `${JSON.stringify({ reports }, null, 2)}\n`);
  const passed = reports.filter((report) => report.decision === "pass").length;
  const split = reports.filter((report) => report.decision === "oracle-split").length;
  const failed = reports.filter((report) => report.decision === "fail").length;
  const malformed = reports.filter((report) => report.decision === "malformed").length;
  const missing = selected.length - reports.length;
  console.log(
    `\noracle gate: ${passed} pass, ${split} oracle-split, ${failed} fail, ${malformed} malformed, ${missing} missing (${reports.length} reviewed)`,
  );
  console.log(`oracle report: ${path.relative(ROOT_DIR, REPORT_PATH)}`);
  if (failed > 0 || missing > 0 || (strict && split > 0)) process.exitCode = 1;
}

await run();
