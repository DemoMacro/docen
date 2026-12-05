import { generateDocumentSync, type DocumentOptions } from "@office-open/docx";
import { getSchema } from "@tiptap/core";
import { describe, expect, it } from "vitest";

import { docxExtensions } from "../core";
import { parseDOCXSync, resolveDocument } from "./docx";

describe("resolveDocument run children", () => {
  it("reads 0.15 text payloads nested under runs", () => {
    const document: DocumentOptions = {
      sections: [
        {
          children: [
            {
              paragraph: {
                children: [
                  {
                    bold: true,
                    size: 28,
                    children: [{ text: "Nested", preserveSpace: true }],
                  },
                ],
              },
            },
          ],
        },
      ],
    };
    const json = resolveDocument(document);
    const text = json.content?.[0]?.content?.[0];

    expect(text).toMatchObject({ type: "text", text: "Nested" });
    expect(text?.marks?.map(({ type }) => type)).toContain("bold");
  });

  it("drops empty <w:t/> runs so the editor schema accepts the document", () => {
    const bytes = generateDocumentSync({
      sections: [
        {
          children: [
            { paragraph: { children: [{ text: "" }, "Starts with an empty run."] } },
            {
              paragraph: {
                children: [
                  { text: "Ends with an empty run.", bold: true },
                  { text: "", bold: true },
                ],
              },
            },
            { paragraph: { children: [{ text: "", break: 1 }, "After a break."] } },
          ],
        },
      ],
    });
    const json = parseDOCXSync(new Uint8Array(bytes as Buffer));

    const doc = getSchema(docxExtensions).nodeFromJSON(json);
    expect(doc.child(0).textContent).toBe("Starts with an empty run.");
    expect(doc.child(1).textContent).toBe("Ends with an empty run.");
    expect(json.content?.[2]?.content?.map(({ type }) => type)).toEqual(["hardBreak", "text"]);
  });
});
