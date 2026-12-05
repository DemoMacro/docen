import { generateDocumentSync, parseDocumentSync } from "@office-open/docx";
import { describe, expect, it } from "vitest";

import { generateDOCXSync, parseDOCXSync, type JSONContent } from "../index";

// Word stores an SVG picture as a raster a:blip with the SVG in an
// asvg:svgBlip extension, and office-open writes one only with both parts.
// Opening such a document and saving it must keep the raster fallback.

const SVG = new TextEncoder().encode(
  '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16"><rect width="16" height="16"/></svg>',
);
// 8-byte PNG signature: the pipeline treats the bytes as opaque.
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

function docxWithSvgPicture(): Uint8Array {
  return new Uint8Array(
    generateDocumentSync({
      sections: [
        {
          children: [
            {
              paragraph: {
                children: [
                  {
                    picture: {
                      type: "svg",
                      data: SVG,
                      fallback: { type: "png", data: PNG },
                      transformation: { width: 100, height: 100 },
                    },
                  },
                ],
              },
            },
          ],
        },
      ],
    }) as Buffer,
  );
}

describe("SVG picture", () => {
  it("keeps its raster fallback through parseDOCX and generateDOCX", () => {
    // The JSON a host persists between open and save.
    const json = JSON.parse(JSON.stringify(parseDOCXSync(docxWithSvgPicture()))) as JSONContent;

    const saved = parseDocumentSync(generateDOCXSync(json));
    const paragraph = saved.sections[0].children[0] as {
      paragraph: {
        children: {
          picture: {
            type: string;
            data?: Uint8Array;
            fallback?: { type: string; data?: Uint8Array };
          };
        }[];
      };
    };
    const { picture } = paragraph.paragraph.children[0];
    expect(picture.type).toBe("svg");
    // office-open parses media into Buffers in Node; compare the bytes.
    expect(new Uint8Array(picture.data ?? [])).toStrictEqual(SVG);
    expect(picture.fallback?.type).toBe("png");
    expect(new Uint8Array(picture.fallback?.data ?? [])).toStrictEqual(PNG);
  });
});
