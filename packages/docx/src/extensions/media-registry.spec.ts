import { generateDocumentSync, parseDocumentSync } from "@office-open/docx";
import { afterEach, describe, expect, it, vi } from "vitest";

import { generateDOCXSync, parseDOCXSync, type JSONContent } from "../index";
import { MEDIA_INLINE_LIMIT } from "./media-registry";

// Cloudflare Workers defines URL.createObjectURL but throws when it is called.
// An oversized picture must still parse, as a data URL src, and save back
// with its bytes intact.

function docxWithPicture(data: Uint8Array): Uint8Array {
  return new Uint8Array(
    generateDocumentSync({
      sections: [
        {
          children: [
            {
              paragraph: {
                children: [
                  { picture: { type: "png", data, transformation: { width: 100, height: 60 } } },
                ],
              },
            },
          ],
        },
      ],
    }) as Buffer,
  );
}

function firstPicture(content: JSONContent): JSONContent | undefined {
  return content.content?.[0]?.content?.[0];
}

describe("media registry without URL.createObjectURL", () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("parses an oversized picture as a data URL and saves its bytes", () => {
    vi.spyOn(URL, "createObjectURL").mockImplementation(() => {
      throw new Error("URL.createObjectURL() is not implemented");
    });
    const oversized = new Uint8Array(MEDIA_INLINE_LIMIT + 1).fill(0x5a);

    const json = parseDOCXSync(docxWithPicture(oversized));
    const image = firstPicture(json);
    expect(image?.type).toBe("image");
    expect(String(image?.attrs?.src)).toMatch(/^data:image\/png;base64,/);

    const saved = parseDocumentSync(generateDOCXSync(json));
    const paragraph = saved.sections[0].children[0] as {
      paragraph: { children: { picture: { data?: Uint8Array } }[] };
    };
    expect(paragraph.paragraph.children[0].picture.data).toStrictEqual(oversized);
  });
});
