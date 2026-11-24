import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import * as fs from "node:fs";
import * as path from "node:path";

import sourceManifest from "./sources.json";

export type OracleFormat = "docx" | "pptx";

export interface OracleSource {
  path: string;
  format: OracleFormat;
  corpusPackage: string;
  id: string;
}

export interface CorpusSourceOptions {
  sources?: readonly CorpusSourceDefinition[];
  allowLocal?: boolean;
  only?: string;
}

interface CorpusSourceDefinition {
  id: string;
  destination: string;
  commit?: string;
}

const ARCHIVE_FAMILIES: Record<string, OracleFormat> = {
  ".docx": "docx",
  ".docm": "docx",
  ".dotx": "docx",
  ".dotm": "docx",
  ".pptx": "pptx",
  ".pptm": "pptx",
  ".potx": "pptx",
  ".potm": "pptx",
};

const LOCKED_SOURCES = sourceManifest.sources as CorpusSourceDefinition[];

export function oracleFormat(file: string): OracleFormat | undefined {
  return ARCHIVE_FAMILIES[path.extname(file).toLowerCase()];
}

function sourceId(root: string, corpusPackage: string, sourcePath: string): string {
  const relativePath = path.relative(root, sourcePath).replaceAll("\\", "/");
  return createHash("sha256").update(`${corpusPackage}:${relativePath}`).digest("hex").slice(0, 16);
}

function walkCorpusFiles(
  root: string,
  corpusPackage: string,
  out: OracleSource[] = [],
  libraryRoot: string = root,
): OracleSource[] {
  let entries: fs.Dirent[];
  try {
    entries = fs.readdirSync(root, { withFileTypes: true });
  } catch {
    return out;
  }
  for (const entry of entries) {
    const item = path.join(root, entry.name);
    if (entry.isDirectory()) {
      if (entry.name !== ".git" && entry.name !== "node_modules") {
        walkCorpusFiles(item, corpusPackage, out, libraryRoot);
      }
      continue;
    }
    const format = oracleFormat(entry.name);
    if (!format) continue;
    out.push({
      path: item,
      format,
      corpusPackage,
      id: sourceId(libraryRoot, corpusPackage, item),
    });
  }
  return out;
}

function isCheckoutReady(root: string, destination: string, pinned: boolean): boolean {
  if (!pinned) return fs.existsSync(path.join(root, destination, ".git"));
  try {
    execFileSync("git", ["rev-parse", "--verify", "--quiet", "HEAD"], {
      cwd: path.join(root, destination),
      stdio: ["ignore", "ignore", "ignore"],
    });
    return true;
  } catch {
    return false;
  }
}

function checkoutCommit(root: string, destination: string): string {
  return (
    execFileSync("git", ["rev-parse", "--verify", "--quiet", "HEAD"], {
      cwd: path.join(root, destination),
      encoding: "utf8",
      stdio: ["ignore", "pipe", "ignore"],
    })?.trim() ?? ""
  );
}

export function loadCorpusSources(root: string, options: CorpusSourceOptions = {}): OracleSource[] {
  const definitions = options.sources ?? LOCKED_SOURCES;
  const sources = options.only
    ? definitions.filter((source) => source.id === options.only)
    : definitions;
  if (options.only && sources.length === 0) {
    const ids = definitions.map((source) => source.id).join(", ");
    throw new Error(`unknown oracle corpus source "${options.only}" — ids: ${ids}`);
  }
  if (options.allowLocal) {
    return walkCorpusFiles(root, "local").sort(
      (left, right) => left.id.localeCompare(right.id) || left.path.localeCompare(right.path),
    );
  }

  const available = sources.filter((source) =>
    isCheckoutReady(root, source.destination, source.commit !== undefined),
  );
  if (available.length < sources.length) {
    const missing = sources
      .filter((source) => !available.includes(source))
      .map((source) => source.destination)
      .join(", ");
    throw new Error(`oracle corpus checkouts are missing: ${missing}. Run pnpm oracle:setup.`);
  }

  for (const source of sources) {
    if (source.commit !== undefined && checkoutCommit(root, source.destination) !== source.commit) {
      throw new Error(
        `oracle corpus checkout ${source.destination} is not pinned at ${source.commit}. Run pnpm oracle:setup.`,
      );
    }
  }

  return available
    .flatMap((source) => walkCorpusFiles(path.join(root, source.destination), source.id))
    .sort((left, right) => left.id.localeCompare(right.id) || left.path.localeCompare(right.path));
}
