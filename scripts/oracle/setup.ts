import { execFileSync } from "node:child_process";
import * as fs from "node:fs";
import * as path from "node:path";
import { fileURLToPath } from "node:url";

import sourceManifest from "./sources.json";
import { sparseCheckoutPattern } from "./sparse";

interface CorpusSource {
  id: string;
  repository: string;
  destination: string;
  commit: string;
}

const ARCHIVE_EXTENSIONS = new Set([
  ".docx",
  ".docm",
  ".dotx",
  ".dotm",
  ".pptx",
  ".pptm",
  ".potx",
  ".potm",
]);

const sources = sourceManifest.sources as CorpusSource[];

function git(args: readonly string[], destination: string, input?: string): string | undefined {
  return execFileSync("git", args, {
    cwd: destination,
    encoding: "utf8",
    input,
    maxBuffer: 16 * 1024 * 1024,
    stdio: input === undefined ? ["ignore", "pipe", "pipe"] : ["pipe", "ignore", "pipe"],
  });
}

function getHead(destination: string): string {
  try {
    return git(["rev-parse", "--verify", "--quiet", "HEAD"], destination)?.trim() ?? "";
  } catch {
    return "";
  }
}

function isSparseCheckout(destination: string): boolean {
  try {
    return git(["config", "--get", "core.sparseCheckout"], destination)?.trim() === "true";
  } catch {
    return false;
  }
}

function officeFiles(destination: string, treeish: string): string[] {
  return (git(["ls-tree", "-r", "--name-only", treeish], destination) ?? "")
    .split(/\r?\n/)
    .filter((file) => ARCHIVE_EXTENSIONS.has(path.extname(file).toLowerCase()));
}

function materializeSparseCorpus(destination: string, treeish: string): void {
  if (!isSparseCheckout(destination)) return;
  const files = officeFiles(destination, treeish);
  git(
    ["sparse-checkout", "set", "--no-cone", "--stdin"],
    destination,
    files.map(sparseCheckoutPattern).join("\n"),
  );
  const missing = files.filter((file) => !fs.existsSync(path.join(destination, file)));
  if (missing.length > 0) {
    throw new Error(`corpus checkout is incomplete: ${missing.length} office files missing`);
  }
}

function setupSource(source: CorpusSource, root: string): void {
  const destination = path.resolve(root, source.destination);
  console.log(`[setup] ${source.id}: checking out ${source.commit}`);

  if (fs.existsSync(path.join(destination, ".git"))) {
    const head = getHead(destination);
    if (!head) {
      console.log(`[setup] ${source.id}: incomplete clone — fetching pinned ${source.commit}`);
      git(["fetch", "--depth=1", "origin", source.commit], destination);
      git(["checkout", "--quiet", "FETCH_HEAD"], destination);
      materializeSparseCorpus(destination, source.commit);
      return;
    }
    if (head === source.commit) {
      console.log(`[setup] ${source.id}: pinned`);
      materializeSparseCorpus(destination, source.commit);
      return;
    } else {
      git(["fetch", "--depth=1", "origin", source.commit], destination);
      git(["checkout", "--quiet", source.commit], destination);
      materializeSparseCorpus(destination, source.commit);
      return;
    }
  }

  fs.mkdirSync(destination, { recursive: true });
  git(["init", "--quiet"], destination);
  git(["remote", "add", "origin", source.repository], destination);
  git(["sparse-checkout", "init", "--no-cone"], destination);
  git(["fetch", "--depth=1", "origin", source.commit], destination);
  git(["checkout", "--quiet", source.commit], destination);
  materializeSparseCorpus(destination, source.commit);
}

const root = path.resolve(
  path.dirname(fileURLToPath(import.meta.url)),
  "../..",
  process.env.DOCEN_ORACLE_ROOT ?? path.join(".temp", "corpus"),
);

const args = process.argv.slice(2);
const only = args.includes("--only") ? args[args.indexOf("--only") + 1] : undefined;
const selectedSources = only ? sources.filter((source) => source.id === only) : sources;
if (only && selectedSources.length === 0) {
  console.error(
    `unknown corpus source "${only}" — ids: ${sources.map((source) => source.id).join(", ")}`,
  );
  process.exit(1);
}

for (const source of selectedSources) setupSource(source, root);
