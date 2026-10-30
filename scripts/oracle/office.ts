import { execFile } from "node:child_process";
import { existsSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

const run = promisify(execFile);
const SCRIPT_PATH = join(dirname(fileURLToPath(import.meta.url)), "export-office.ps1");

export type OfficeEngine = "word" | "wps";

export interface OfficeExportOptions {
  timeoutMs?: number;
}

export interface OfficeEngineMetadata {
  name: string;
  version: string;
  path: string;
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
    const metadata = JSON.parse(stdout.trim()) as OfficeEngineMetadata;
    if (!existsSync(outputPath)) {
      throw new Error(`${engine} oracle export failed: ${outputPath}`);
    }
    return metadata;
  } catch (error) {
    if (inputPath.toLowerCase().endsWith(".pptx") && engine === "word") {
      await new Promise<void>((resolve) => {
        execFile("taskkill", ["/IM", "POWERPNT.EXE", "/F"], { windowsHide: true }, () => resolve());
      });
    }
    writeFileSync(
      `${outputPath}.failed`,
      `${error instanceof Error ? error.message : String(error)}\n`,
    );
    throw error;
  }
}
