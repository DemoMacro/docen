import { describe, expect, it } from "vitest";

import { officeJobBatches, sanitizeOfficeExportError } from "./office";

describe("office oracle errors", () => {
  it("dispatches mixed corpus files to separate Word and PowerPoint batches", () => {
    const jobs = ["a.docx", "b.pptx", "c.DOTM", "d.potx"].map((inputPath) => ({
      inputPath,
      outputPath: inputPath + ".pdf",
    }));
    expect(officeJobBatches(jobs)).toEqual([
      [jobs[0], jobs[2]],
      [jobs[1], jobs[3]],
    ]);
  });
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

  it("uses the stable reason from an Office subprocess failure", () => {
    expect(
      sanitizeOfficeExportError(
        "Command failed: E:\\docen\\export-office.ps1\r\noffice-export-unexpected-vendor\r\nAt E:\\docen\\export-office.ps1:88",
      ),
    ).toBe("office-export-unexpected-vendor");
  });
});
