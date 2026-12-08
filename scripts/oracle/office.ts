import { execFile } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

import { oracleFormat } from "./source";

const run = promisify(execFile);
const SCRIPT_PATH = join(dirname(fileURLToPath(import.meta.url)), "export-office.ps1");
const NATIVE_POWERSHELL_PATH = join(
  process.env.SystemRoot ?? join("C:", "Windows"),
  process.arch === "ia32" ? "Sysnative" : "System32",
  "WindowsPowerShell",
  "v1.0",
  "powershell.exe",
);
const OFFICE_POWERSHELL_PATH = join(
  process.env.SystemRoot ?? join("C:", "Windows"),
  "SysWOW64",
  "WindowsPowerShell",
  "v1.0",
  "powershell.exe",
);

export function sanitizeOfficeExportError(error: unknown): string {
  const message = String(error instanceof Error ? error.message : error);
  const code =
    /^(?:office-export-[a-z-]+|document-open-failed)(?::(?:-?\d+|0x[\da-f]+))?\r?$/im.exec(message);
  if (code) return code[0].trim();
  return message
    .replace(/["']([A-Za-z]:[\\/][^"']+)["']/g, "<local-path>")
    .replace(/[A-Za-z]:[\\/].*?\.[A-Za-z0-9]{1,8}(?=[\s"'|<>)]|$)/g, "<local-path>")
    .replace(/[A-Za-z]:[\\/][^\s"'|<>]+/g, "<local-path>");
}

function writeExportFailure(outputPath: string, error: unknown): void {
  writeFileSync(`${outputPath}.failed`, `${sanitizeOfficeExportError(error)}\n`);
}

export function readOfficeExportFailure(outputPath: string): string {
  const failurePath = `${outputPath}.failed`;
  if (existsSync(failurePath)) {
    const error = readFileSync(failurePath, "utf8").trim();
    if (error) return sanitizeOfficeExportError(error);
  }
  return existsSync(outputPath) ? "office-export-unverified-cache" : "office-export-missing-pdf";
}

function isExportTimeout(error: unknown): boolean {
  return error instanceof Error && "killed" in error && error.killed === true;
}

export type OfficeEngine = "word" | "wps";

export interface OfficeExportOptions {
  timeoutMs?: number;
}

export interface OfficeEngineMetadata {
  name: string;
  version: string;
  vendor: "microsoft" | "kingsoft";
}

export interface OfficeExportJob {
  inputPath: string;
  outputPath: string;
}

interface OfficeExportResult extends OfficeExportJob {
  ok: boolean;
  name?: string;
  version?: string;
  path?: string;
  error?: string;
}

const OFFICE_BATCH_SIZE = 25;

async function powerPointBootstrap(directory: string): Promise<string> {
  const { generatePresentation } = await import("@office-open/pptx");
  const file = join(directory, "oracle-bootstrap.pptx");
  writeFileSync(file, await generatePresentation({ slides: [{}] }, { type: "uint8array" }));
  return file;
}

export function officeJobBatches(jobs: readonly OfficeExportJob[]): OfficeExportJob[][] {
  const groups = new Map<string, OfficeExportJob[]>();
  for (const job of jobs) {
    const format = oracleFormat(job.inputPath);
    if (!format) throw new Error("Unsupported Office export format");
    const group = groups.get(format);
    if (group) group.push(job);
    else groups.set(format, [job]);
  }
  const batches: OfficeExportJob[][] = [];
  for (const group of groups.values()) {
    for (let index = 0; index < group.length; index += OFFICE_BATCH_SIZE)
      batches.push(group.slice(index, index + OFFICE_BATCH_SIZE));
  }
  return batches;
}

function toEngineMetadata(
  exported: Omit<OfficeEngineMetadata, "vendor"> & { path: string },
): OfficeEngineMetadata {
  return {
    name: exported.name,
    version: exported.version,
    vendor: exported.path.toLowerCase().includes("kingsoft") ? "kingsoft" : "microsoft",
  };
}

function parseExportResults(stdout: string): OfficeExportResult[] {
  const results: OfficeExportResult[] = [];
  for (const line of stdout.split(/\r?\n/)) {
    const trimmed = line.trim();
    if (!trimmed.startsWith("{")) continue;
    try {
      results.push(JSON.parse(trimmed) as OfficeExportResult);
    } catch {
      continue;
    }
  }
  return results;
}

export async function exportOfficePdf(
  inputPath: string,
  outputPath: string,
  engine: OfficeEngine,
  options: OfficeExportOptions = {},
): Promise<OfficeEngineMetadata> {
  const timeoutMs = options.timeoutMs ?? 120_000;
  const nativePowerPoint = engine === "word" && oracleFormat(inputPath) === "pptx";
  const directory = nativePowerPoint ? mkdtempSync(join(tmpdir(), "docen-office-")) : undefined;
  try {
    const bootstrap = directory ? ["-BootstrapPath", await powerPointBootstrap(directory)] : [];
    const { stdout } = await run(
      nativePowerPoint ? NATIVE_POWERSHELL_PATH : OFFICE_POWERSHELL_PATH,
      [
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        SCRIPT_PATH,
        "-InputPath",
        inputPath,
        "-OutputPath",
        outputPath,
        "-Engine",
        engine,
        ...bootstrap,
      ],
      { timeout: timeoutMs, windowsHide: true },
    );
    const exported = JSON.parse(stdout.trim()) as Omit<OfficeEngineMetadata, "vendor"> & {
      path: string;
    };
    if (!existsSync(outputPath)) {
      throw new Error(`${engine} oracle export failed: ${outputPath}`);
    }
    return toEngineMetadata(exported);
  } catch (error) {
    const message = isExportTimeout(error)
      ? `office-export-timeout:${timeoutMs}`
      : sanitizeOfficeExportError(error);
    writeFileSync(`${outputPath}.failed`, `${message}\n`);
    throw new Error(message);
  } finally {
    if (directory) rmSync(directory, { recursive: true, force: true });
  }
}

export async function exportOfficePdfBatch(
  jobs: readonly OfficeExportJob[],
  engine: OfficeEngine,
  options: OfficeExportOptions = {},
): Promise<Map<string, OfficeEngineMetadata>> {
  const metadataByOutput = new Map<string, OfficeEngineMetadata>();
  for (const chunk of officeJobBatches(jobs)) {
    const timeoutMs = options.timeoutMs ?? chunk.length * 15_000 + 30_000;
    const nativePowerPoint = engine === "word" && oracleFormat(chunk[0]!.inputPath) === "pptx";
    for (const job of chunk) {
      rmSync(`${job.outputPath}.failed`, { force: true });
    }
    const manifestDirectory = mkdtempSync(join(tmpdir(), "docen-office-"));
    const manifestPath = join(manifestDirectory, "manifest.json");
    try {
      writeFileSync(manifestPath, `${JSON.stringify(chunk)}\n`);
      const bootstrap = nativePowerPoint
        ? ["-BootstrapPath", await powerPointBootstrap(manifestDirectory)]
        : [];
      const { stdout } = await run(
        nativePowerPoint ? NATIVE_POWERSHELL_PATH : OFFICE_POWERSHELL_PATH,
        [
          "-NoProfile",
          "-NonInteractive",
          "-ExecutionPolicy",
          "Bypass",
          "-File",
          SCRIPT_PATH,
          "-Engine",
          engine,
          "-ManifestPath",
          manifestPath,
          ...bootstrap,
        ],
        {
          timeout: timeoutMs,
          windowsHide: true,
          maxBuffer: 16 * 1024 * 1024,
        },
      );
      const results = parseExportResults(stdout);
      for (const result of results) {
        if (!result.ok || !result.name || !result.version || !result.path) {
          writeExportFailure(result.outputPath, result.error ?? "office-export-failed");
          continue;
        }
        metadataByOutput.set(
          result.outputPath,
          toEngineMetadata({ name: result.name, version: result.version, path: result.path }),
        );
      }
      for (const job of chunk) {
        if (!metadataByOutput.has(job.outputPath) && !existsSync(`${job.outputPath}.failed`)) {
          writeExportFailure(job.outputPath, "office-export-missing-result");
        }
      }
    } catch (error) {
      const message = isExportTimeout(error)
        ? `office-export-timeout:${timeoutMs}`
        : sanitizeOfficeExportError(error);
      const partialStdout =
        typeof error === "object" &&
        error !== null &&
        "stdout" in error &&
        typeof error.stdout === "string"
          ? error.stdout
          : "";
      const results = parseExportResults(partialStdout);
      for (const result of results) {
        if (!result.ok || !result.name || !result.version || !result.path) {
          writeExportFailure(result.outputPath, result.error ?? "office-export-failed");
          continue;
        }
        metadataByOutput.set(
          result.outputPath,
          toEngineMetadata({ name: result.name, version: result.version, path: result.path }),
        );
      }
      for (const job of chunk) {
        if (!metadataByOutput.has(job.outputPath) && !existsSync(`${job.outputPath}.failed`)) {
          writeFileSync(`${job.outputPath}.failed`, `${message}\n`);
        }
      }
    } finally {
      rmSync(manifestDirectory, { recursive: true, force: true });
    }
  }
  return metadataByOutput;
}
