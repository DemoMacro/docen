import { execFileSync } from "node:child_process";
import * as fs from "node:fs";
import * as os from "node:os";
import * as path from "node:path";

import { afterEach, describe, expect, it } from "vitest";

import { loadCorpusSources } from "./source";

const roots: string[] = [];

function makeRoot(): string {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), "docen-oracle-"));
  roots.push(root);
  return root;
}

function writeCheckout(root: string, destination: string, files: string[]): void {
  fs.mkdirSync(path.join(root, destination, ".git"), { recursive: true });
  for (const file of files) {
    const target = path.join(root, destination, file);
    fs.mkdirSync(path.dirname(target), { recursive: true });
    fs.writeFileSync(target, file);
  }
  const cwd = path.join(root, destination);
  execFileSync("git", ["init", "--quiet"], { cwd });
  execFileSync("git", ["config", "user.email", "corpus@example.com"], { cwd });
  execFileSync("git", ["config", "user.name", "Corpus"], { cwd });
  execFileSync("git", ["add", "."], { cwd });
  execFileSync("git", ["commit", "--quiet", "-m", "corpus"], { cwd });
}

describe("oracle corpus sources", () => {
  afterEach(() => {
    for (const root of roots.splice(0)) fs.rmSync(root, { recursive: true, force: true });
  });

  it("discovers document and presentation variants from pinned checkouts", () => {
    const root = makeRoot();
    writeCheckout(root, "sample", [
      "test.docx",
      "test.docm",
      "test.pptx",
      "test.potm",
      "test.xlsx",
    ]);
    const sources = loadCorpusSources(root, {
      sources: [{ id: "sample", destination: "sample" }],
    });
    expect(sources).toHaveLength(4);
    expect(sources.filter((source) => source.format === "docx")).toHaveLength(2);
    expect(sources.filter((source) => source.format === "pptx")).toHaveLength(2);
    expect(sources.every((source) => source.corpusPackage === "sample")).toBe(true);
  }, 15_000);

  it("gives stable path-derived ids independent of corpus bytes", () => {
    const root = makeRoot();
    writeCheckout(root, "sample", ["first/same.docx", "second/same.docx"]);
    fs.writeFileSync(
      path.join(root, "sample", "second", "same.docx"),
      fs.readFileSync(path.join(root, "sample", "first", "same.docx")),
    );

    const sources = loadCorpusSources(root, {
      sources: [{ id: "sample", destination: "sample" }],
    });
    expect(sources).toHaveLength(2);
    expect(new Set(sources.map((source) => source.id)).size).toBe(2);
    fs.writeFileSync(
      path.join(root, "sample", "first", "same.docx"),
      fs.readFileSync(path.join(root, "sample", "second", "same.docx")),
    );
    expect(
      loadCorpusSources(root, {
        sources: [{ id: "sample", destination: "sample" }],
      }).map((source) => source.id),
    ).toEqual(sources.map((source) => source.id));
  }, 15_000);

  it("narrows discovery to one configured source", () => {
    const root = makeRoot();
    writeCheckout(root, "first", ["first.docx"]);
    writeCheckout(root, "second", ["second.pptx"]);
    const sources = [
      { id: "first", destination: "first" },
      { id: "second", destination: "second" },
    ] as const;

    expect(
      loadCorpusSources(root, { sources, only: "second" }).map((source) => source.format),
    ).toEqual(["pptx"]);
    expect(() => loadCorpusSources(root, { sources, only: "missing" })).toThrow(
      'unknown oracle corpus source "missing" — ids: first, second',
    );
  }, 15_000);

  it("requires opt-in for local one-off directories", () => {
    const root = makeRoot();
    fs.mkdirSync(path.join(root, ".git"), { recursive: true });
    fs.writeFileSync(path.join(root, "one.pptx"), "pptx");
    const sources = loadCorpusSources(root, {
      sources: [{ id: "missing", destination: "missing" }],
      allowLocal: true,
    });
    expect(sources).toHaveLength(1);
    expect(sources[0]).toMatchObject({ corpusPackage: "local", format: "pptx" });
  });

  it("rejects a checkout that drifted from its pinned commit", () => {
    const root = makeRoot();
    writeCheckout(root, "sample", ["first.docx"]);
    const commit = execFileSync("git", ["rev-parse", "HEAD"], {
      cwd: path.join(root, "sample"),
      encoding: "utf8",
    }).trim();
    writeCheckout(root, "drifted", ["second.docx"]);
    const drifted = execFileSync("git", ["rev-parse", "HEAD"], {
      cwd: path.join(root, "drifted"),
      encoding: "utf8",
    }).trim();

    expect(() =>
      loadCorpusSources(root, {
        sources: [
          { id: "sample", destination: "sample", commit },
          { id: "drifted", destination: "drifted", commit: `${drifted.slice(0, 8)}pinned` },
        ],
      }),
    ).toThrow(`oracle corpus checkout drifted is not pinned at ${drifted.slice(0, 8)}pinned`);
  }, 15_000);

  it("fails when a pinned checkout is absent", () => {
    const root = makeRoot();
    expect(() =>
      loadCorpusSources(root, {
        sources: [{ id: "missing", destination: "missing" }],
      }),
    ).toThrow("oracle corpus checkouts are missing: missing");
  });
});
