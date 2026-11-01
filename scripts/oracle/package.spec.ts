import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";

import { reviewOraclePackage } from "./package";

describe("oracle package review", () => {
  it("classifies encrypted CFB containers separately", () => {
    const source = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

    expect(reviewOraclePackage(source, "docx")).toMatchObject({ status: "encrypted" });
    expect(reviewOraclePackage(source, "pptx")).toMatchObject({ status: "encrypted" });
  });

  it("uses the primary office relationship instead of a hardcoded part", () => {
    const source = zipSync({
      "_rels/.rels": strToU8(
        `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="custom/document.xml"/></Relationships>`,
      ),
      "custom/document.xml": strToU8(
        `<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`,
      ),
    });

    expect(reviewOraclePackage(new Uint8Array(source), "docx")).toMatchObject({
      status: "valid",
      primaryPart: "custom/document.xml",
    });
  });

  it("classifies a package with the wrong primary root", () => {
    const source = zipSync({
      "_rels/.rels": strToU8(
        `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="document.xml"/></Relationships>`,
      ),
      "document.xml": strToU8(`<?xml version="1.0"?><x:other xmlns:x="urn:test"/>`),
    });

    expect(reviewOraclePackage(new Uint8Array(source), "docx")).toMatchObject({
      status: "invalid-package",
    });
  });
});
