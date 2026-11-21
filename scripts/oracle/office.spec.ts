import { describe, expect, it } from "vitest";

import { sanitizeOfficeExportError } from "./office";

describe("office oracle errors", () => {
  it("removes local paths from per-file export errors", () => {
    expect(
      sanitizeOfficeExportError(
        "Command failed for E:\\office-open\\.temp\\corpus\\sample.docx at E:\\docen\\.temp\\oracle\\sample\\word.pdf",
      ),
    ).toBe("Command failed for <local-path> at <local-path>");
  });

  it("preserves actionable error text", () => {
    expect(sanitizeOfficeExportError("office-export-failed:0x80010001")).toBe(
      "office-export-failed:0x80010001",
    );
  });
});
