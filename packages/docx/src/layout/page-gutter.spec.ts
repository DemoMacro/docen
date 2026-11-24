// @vitest-environment happy-dom
import { flowBoxForPage } from "@docen/layout";
import { generateDocumentSync, parseDocumentSync } from "@office-open/docx";
import { describe, expect, it } from "vitest";

import { projectDocument } from "./index";

describe("DOCX horizontal binding gutter", () => {
  it.each([
    { mirrorMargins: true, rtlGutter: false, odd: [168, 48], even: [48, 168] },
    { mirrorMargins: false, rtlGutter: false, odd: [168, 48], even: [168, 48] },
    { mirrorMargins: false, rtlGutter: true, odd: [144, 72], even: [144, 72] },
  ])(
    "places the gutter on the binding edge (mirror=$mirrorMargins, rtl=$rtlGutter)",
    ({ mirrorMargins, rtlGutter, odd, even }) => {
      const bytes = generateDocumentSync({
        settings: { mirrorMargins },
        sections: [
          {
            properties: {
              rtlGutter,
              pageSize: { width: 12240, height: 15840 },
              pageMargin: { top: 1440, bottom: 1440, left: 2160, right: 720, gutter: 360 },
            },
            children: [
              { paragraph: "First page" },
              { paragraph: { pageBreakBefore: true, text: "Second page" } },
            ],
          },
        ],
      });
      const { flow } = projectDocument(parseDocumentSync(bytes)).sections[0]!;
      for (const [index, margins] of [odd, even].entries()) {
        const page = flowBoxForPage(flow, index);
        expect(page.contentWidthPx).toBe(600);
        expect([
          page.contentLeftPx,
          page.pageWidthPx - page.contentLeftPx - page.contentWidthPx,
        ]).toEqual(margins);
      }
    },
  );
});
