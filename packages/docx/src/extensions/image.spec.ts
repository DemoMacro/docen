import { generateDocumentSync, parseDocumentSync, type PictureOptions } from "@office-open/docx";
import { describe, expect, it } from "vitest";

import { generateDOCXSync, parseDOCXSync, type JSONContent } from "../index";
import { parseDocx, renderDocx } from "./image";

describe("DOCX image projection", () => {
  it("keeps a linked-only picture addressable after parsing", () => {
    const picture: PictureOptions = {
      type: "png",
      sourceUrl: "https://example.com/image.png",
      transformation: { width: 914400, height: 457200 },
    };

    expect(parseDocx(picture)).toMatchObject({
      src: "https://example.com/image.png",
      width: 96,
      height: 48,
    });
    expect(renderDocx({ type: "image", attrs: parseDocx(picture) })).toMatchObject({
      picture: {
        type: "png",
        sourceUrl: "https://example.com/image.png",
        transformation: { width: "96px", height: "48px" },
      },
    });
  });

  it("accepts universal measurement strings and canonical effect extents", () => {
    const result = renderDocx({
      type: "image",
      attrs: {
        src: "data:image/png;base64,AA==",
        width: 96,
        height: 48,
        effectExtent: { left: 100, top: 200, right: 300, bottom: 400 },
      },
    });

    expect(result).toMatchObject({
      picture: {
        transformation: {
          width: "96px",
          height: "48px",
          effectExtent: { left: 100, top: 200, right: 300, bottom: 400 },
        },
      },
    });
  });
});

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
