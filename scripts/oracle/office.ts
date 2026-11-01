import { execFile } from "node:child_process";
import { existsSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

const run = promisify(execFile);
const SCRIPT_PATH = join(dirname(fileURLToPath(import.meta.url)), "export-office.ps1");

function sanitizeOfficeExportError(error: unknown): string {
  return String(error instanceof Error ? error.message : error).replace(
    /[A-Za-z]:[\\/](?:[^\r\n"'|<>]*[^\r\n"'|<>\s.)])/g,
    "<local-path>",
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

export async function exportOfficePdf(
  inputPath: string,
  outputPath: string,
  engine: OfficeEngine,
  options: OfficeExportOptions = {},
): Promise<OfficeEngineMetadata> {
  const timeoutMs = options.timeoutMs ?? 120_000;
  try {
    const { stdout } = await run(
      "powershell.exe",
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
    const message = sanitizeOfficeExportError(error);
    writeFileSync(`${outputPath}.failed`, `${message}\n`);
    throw new Error(message);
  }
}
