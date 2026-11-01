import { describe, expect, it } from "vitest";

import { cacheFingerprint } from "./cache";

describe("oracle cache fingerprints", () => {
  it("uses every scope and value", () => {
    const values = ["docx", new Uint8Array([1, 2, 3])] as const;
    const expected = cacheFingerprint("projection-v2", values);

    expect(cacheFingerprint("projection-v2", values)).toBe(expected);
    expect(cacheFingerprint("projection-v3", values)).not.toBe(expected);
    expect(cacheFingerprint("projection-v2", ["pptx", new Uint8Array([1, 2, 3])])).not.toBe(
      expected,
    );
    expect(cacheFingerprint("projection-v2", ["docx", new Uint8Array([1, 2, 4])])).not.toBe(
      expected,
    );
  });
});
