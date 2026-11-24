import { execFile } from "node:child_process";
import type { ExecFileException } from "node:child_process";
import { existsSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

import { oracleFormat } from "./source";

const run = promisify(execFile);
const SCRIPT_PATH = join(dirname(fileURLToPath(import.meta.url)), "export-office.ps1");
const OFFICE_POWERSHELL_PATH = join(
  process.env.SystemRoot ?? join("C:", "Windows"),
  "SysWOW64",
  "WindowsPowerShell",
  "v1.0",
  "powershell.exe",
);

export function sanitizeOfficeExportError(error: unknown): string {
  return String(error instanceof Error ? error.message : error)
    .replace(/["']([A-Za-z]:[\\/][^"']+)["']/g, "<local-path>")
    .replace(/[A-Za-z]:[\\/].*?\.[A-Za-z0-9]{1,8}(?=[\s"'|<>)]|$)/g, "<local-path>")
    .replace(/[A-Za-z]:[\\/][^\s"'|<>]+/g, "<local-path>");
}

function writeExportFailure(outputPath: string, error: unknown): void {
  writeFileSync(`${outputPath}.failed`, `${sanitizeOfficeExportError(error)}\n`);
}

function isExportTimeout(error: unknown): error is ExecFileException {
  return (
    error instanceof Error && "killed" in error && Boolean((error as ExecFileException).killed)
  );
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
  try {
    const { stdout } = await run(
      OFFICE_POWERSHELL_PATH,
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
      ],
      { timeout: timeoutMs, windowsHide: true },
    );
    const exported = JSON.parse(stdout.trim()) as Omit<OfficeEngineMetadata, "vendor"> & {
      path: string;
    };
    const metadata: OfficeEngineMetadata = {
      name: exported.name,
      version: exported.version,
      vendor: exported.path.toLowerCase().includes("kingsoft") ? "kingsoft" : "microsoft",
    };
    if (!existsSync(outputPath)) {
      throw new Error(`${engine} oracle export failed: ${outputPath}`);
    }
    return metadata;
  } catch (error) {
    const message = isExportTimeout(error)
      ? `office-export-timeout:${timeoutMs}`
      : sanitizeOfficeExportError(error);
    writeFileSync(`${outputPath}.failed`, `${message}\n`);
    throw new Error(message);
  }
}

export async function exportOfficePdfBatch(
  jobs: readonly OfficeExportJob[],
  engine: OfficeEngine,
  options: OfficeExportOptions = {},
): Promise<Map<string, OfficeEngineMetadata>> {
  const metadataByOutput = new Map<string, OfficeEngineMetadata>();
  const timeoutMs = options.timeoutMs ?? 60_000;
  for (const chunk of officeJobBatches(jobs)) {
    for (const job of chunk) {
      rmSync(`${job.outputPath}.failed`, { force: true });
    }
    const manifestDirectory = mkdtempSync(join(tmpdir(), "docen-office-"));
    const manifestPath = join(manifestDirectory, "manifest.json");
    try {
      writeFileSync(manifestPath, `${JSON.stringify(chunk)}\n`);
      const { stdout } = await run(
        OFFICE_POWERSHELL_PATH,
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
        ],
        {
          timeout: chunk.length * 15_000 + 30_000,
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
          writeFileSync(`${job.outputPath}.failed`, "office-export-timeout:batch\n");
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
