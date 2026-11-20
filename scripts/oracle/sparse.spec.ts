import { execFileSync } from "node:child_process";
import * as fs from "node:fs";
import * as os from "node:os";
import * as path from "node:path";

import { describe, expect, it } from "vitest";

import { sparseCheckoutPattern } from "./sparse";

describe("sparse checkout paths", () => {
  it("escapes gitignore pattern characters", () => {
    expect(sparseCheckoutPattern("[HC] sample/[1]*?.docx")).toBe(
      "\\[HC\\] sample/\\[1\\]\\*\\?.docx",
    );
  });

  it("escapes backslashes before other pattern characters", () => {
    expect(sparseCheckoutPattern("folder\\[sample].docx")).toBe("folder\\\\\\[sample\\].docx");
  });

  it("materializes paths containing brackets in non-cone mode", () => {
    const root = fs.mkdtempSync(path.join(os.tmpdir(), "docen-sparse-"));
    const file = "docs/[HC] sample.docx";

    try {
      fs.mkdirSync(path.dirname(path.join(root, file)), { recursive: true });
      fs.writeFileSync(path.join(root, file), "sample");
      const git = (args: string[], input?: string): void => {
        execFileSync("git", args, {
          cwd: root,
          input,
          stdio: input === undefined ? "ignore" : ["pipe", "ignore", "pipe"],
        });
      };

      git(["init", "--quiet"]);
      git(["config", "user.email", "corpus@example.com"]);
      git(["config", "user.name", "Corpus"]);
      git(["add", "--", file]);
      git(["commit", "--quiet", "-m", "corpus"]);
      git(["sparse-checkout", "init", "--no-cone"]);
      git(["sparse-checkout", "set", "--no-cone", "--stdin"], sparseCheckoutPattern(file));

      expect(fs.existsSync(path.join(root, file))).toBe(true);
    } finally {
      fs.rmSync(root, { recursive: true, force: true });
    }
  });
});
