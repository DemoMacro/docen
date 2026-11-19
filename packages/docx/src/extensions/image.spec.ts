import type { PictureOptions } from "@office-open/docx";
import { describe, expect, it } from "vitest";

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
