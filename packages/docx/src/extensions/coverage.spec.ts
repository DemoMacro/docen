import type { DocumentOptions, ParagraphChild, RunOptions, SectionChild } from "@office-open/docx";
import { generateDocumentSync, parseDocumentSync } from "@office-open/docx";
import type { JSONContent } from "@tiptap/core";
import { getSchema } from "@tiptap/core";
import { describe, expect, it } from "vitest";

import { compileDocument, docxExtensions, resolveDocument } from "../index";
import {
  PARAGRAPH_CHILD_DISPOSITIONS,
  RUN_CHILDREN_PASSTHROUGH,
  SECTION_CHILD_DISPOSITIONS,
} from "./coverage";

/**
 * Round-trip proof of the coverage registry: coverage.ts claims a disposition
 * for every office-open union branch, this spec drives one fixture per branch
 * through resolve → compile and proves the claim.
 *
 *  - editable: the owning node/mark engages on resolve (NOT the passthrough
 *    atom), and the compiled output keeps the branch + a probe field.
 *  - passthrough: the verbatim atom carries it and compile deep-equals the
 *    original fixture (byte-faithful).
 *  - dropped (run children): the shape is really absent after compile — guards
 *    against the table drifting from reality in the forgiving direction.
 *
 * The fixture/probe records are keyed by the disposition tables, so a tag
 * moving between dispositions (or a new office-open branch) fails to compile
 * until the spec is taught the branch — the registry claims, this file proves.
 */

// 1×1 PNG header bytes — content is opaque to the pipeline (base64 round-trip).
const PNG_BYTES = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

/** Resolve a single-section document holding exactly these children, then
 *  compile it back. Returns both legs for route/field assertions. */
function roundTrip(children: SectionChild[]) {
  const doc: DocumentOptions = { sections: [{ children }] };
  const json = resolveDocument(doc, docxExtensions);
  const out = compileDocument(json, docxExtensions);
  return { json, compiled: out.sections[out.sections.length - 1].children };
}

/** Resolve a paragraph holding exactly one inline child, compile back. */
function roundTripInline(child: ParagraphChild) {
  return roundTrip([{ paragraph: { children: [child] } }]);
}

/** Node and mark type names present anywhere in a resolved document. */
function collectTypes(node: JSONContent, into = new Set<string>()): Set<string> {
  if (node?.type) into.add(node.type);
  for (const mark of node?.marks ?? []) if (mark.type) into.add(mark.type);
  for (const child of node?.content ?? []) collectTypes(child, into);
  return into;
}

/** First inline child of the single compiled paragraph. */
function firstInline(compiled: SectionChild[]): ParagraphChild | undefined {
  const para = compiled[0] as { paragraph: { children?: ParagraphChild[] } };
  return para.paragraph.children?.[0];
}

// ── SectionChild (block level) ──

const SECTION_FIXTURES: Record<keyof typeof SECTION_CHILD_DISPOSITIONS, () => SectionChild> = {
  paragraph: () => ({ paragraph: { text: "plain" } }),
  table: () => ({
    table: { rows: [{ cells: [{ children: [{ paragraph: { text: "cell" } }] }] }] },
  }),
  toc: () => ({
    toc: { captionLabel: "Table", entries: [{ paragraph: { text: "entry" } }] },
  }),
  sdt: () => ({
    sdt: { properties: { tag: "other" }, children: [{ paragraph: { text: "x" } }] },
  }),
  textbox: () => ({
    textbox: { text: "box", children: [{ paragraph: { text: "in-box" } }] },
  }),
  altChunk: () => ({
    altChunk: { data: "PGh0bWw+", contentType: "text/html", extension: "html" },
  }),
  customXml: () => ({ customXml: { element: "CX", children: [] } }),
  subDoc: () => ({ subDoc: { sourceUrl: "https://example.com/sub.docx" } }),
  bookmarkStart: () => ({ bookmarkStart: { id: 1, name: "bm" } }),
  bookmarkEnd: () => ({ bookmarkEnd: { id: 1 } }),
  rawXml: () => ({ rawXml: "<w:p><w:r><w:t>raw</w:t></w:r></w:p>" }),
};

/** Editable claims: the owning node type on the resolve side + a narrow field
 *  probe on the compile side (editor-equivalent rewrites are allowed — the
 *  branch identity and a representative field must survive). */
type SectionEditable = {
  [
    K in keyof typeof SECTION_CHILD_DISPOSITIONS as (typeof SECTION_CHILD_DISPOSITIONS)[K] extends {
      editable: string;
    }
      ? K
      : never
  ]: {
    node: string;
    probe: (compiled: SectionChild[]) => void;
  };
};

const SECTION_EDITABLE: SectionEditable = {
  paragraph: {
    node: "paragraph",
    probe: (compiled) => {
      // compile collapses a text-only paragraph to the string shorthand.
      expect((compiled[0] as { paragraph: string | { text?: string } }).paragraph).toBe("plain");
    },
  },
  table: {
    node: "table",
    probe: (compiled) => {
      const table = (
        compiled[0] as {
          table: { rows: { cells: { children: { paragraph: string | { text?: string } }[] }[] }[] };
        }
      ).table;
      expect(table.rows).toHaveLength(1);
      expect(table.rows[0].cells[0].children[0].paragraph).toBe("cell");
    },
  },
  toc: {
    node: "tocField",
    probe: (compiled) => {
      const toc = (
        compiled[0] as {
          toc: { captionLabel?: string; entries: { paragraph: string | { text?: string } }[] };
        }
      ).toc;
      expect(toc.captionLabel).toBe("Table");
      // entries collapse to the string shorthand like plain paragraphs.
      expect(toc.entries[0].paragraph).toBe("entry");
    },
  },
  sdt: {
    node: "sdtBlock",
    probe: (compiled) => {
      const sdt = (
        compiled[0] as {
          sdt: { properties: { tag?: string }; children: unknown[] };
        }
      ).sdt;
      expect(sdt.properties.tag).toBe("other");
      // The content paragraph collapses to the string shorthand.
      expect(sdt.children[0]).toEqual({ paragraph: "x" });
    },
  },
  textbox: {
    node: "textbox",
    probe: (compiled) => {
      const box = (
        compiled[0] as {
          textbox: { text?: string; children: unknown[] };
        }
      ).textbox;
      // The residual paragraph option rides the box verbatim; the content
      // paragraph collapses to the string shorthand.
      expect(box.text).toBe("box");
      expect(box.children[0]).toEqual({ paragraph: "in-box" });
    },
  },
};

describe("SectionChild dispositions", () => {
  for (const [tag, disposition] of Object.entries(SECTION_CHILD_DISPOSITIONS)) {
    it(`${tag} → ${JSON.stringify(disposition)}`, () => {
      const fixture = SECTION_FIXTURES[tag as keyof typeof SECTION_FIXTURES]();
      const { json, compiled } = roundTrip([fixture]);
      const types = collectTypes(json);
      if ("editable" in disposition) {
        const claim = SECTION_EDITABLE[tag as keyof typeof SECTION_EDITABLE];
        expect(types.has(claim.node), `resolved doc must contain a ${claim.node} node`).toBe(true);
        claim.probe(compiled);
      } else {
        expect(types.has("passthrough"), "must ride the block passthrough atom").toBe(true);
        expect(compiled).toEqual([fixture]);
      }
    });
  }
});

// ── ParagraphChild (inline level) ──

const INLINE_FIXTURES: Record<keyof typeof PARAGRAPH_CHILD_DISPOSITIONS, () => ParagraphChild> = {
  // Editable branches.
  table: () => ({
    table: { rows: [{ cells: [{ children: [{ paragraph: { text: "inline" } }] }] }] },
  }),
  chartEx: () => ({
    chartEx: {
      transformation: { width: 100, height: 60 },
      chart: {
        plotArea: {
          region: { series: [{ layout: "waterfall" }] },
          axes: [{ id: 0, scaling: { kind: "category" }, tickLabels: {} }],
        },
      },
    },
  }),
  wordprocessingCanvas: () => ({
    wordprocessingCanvas: { children: [], transformation: { width: 100, height: 60 } },
  }),
  picture: () => ({
    picture: {
      type: "png",
      data: PNG_BYTES,
      transformation: { width: 100, height: 60 },
      altText: { name: "probe" },
    },
  }),
  hyperlink: () => ({
    hyperlink: { url: "https://example.com", tooltip: "probe", children: [{ text: "link" }] },
  }),
  insertion: () => ({
    insertion: {
      id: 1,
      author: "a",
      date: "2024-01-01T00:00:00Z",
      children: [{ text: "ins" }],
    },
  }),
  deletion: () => ({
    deletion: { id: 2, author: "a", date: "2024-01-01T00:00:00Z", children: [{ text: "del" }] },
  }),
  pageBreak: () => ({ pageBreak: true }),
  columnBreak: () => ({ columnBreak: true }),
  wpsShape: () => ({
    wpsShape: { children: [{ text: "box" }], transformation: { width: 100, height: 60 } },
  }),
  chart: () => ({
    chart: {
      type: "column",
      categories: ["Q1", "Q2"],
      series: [{ name: "Sales", values: [120, 90] }],
      transformation: { width: 100, height: 60 },
    },
  }),
  // One wps member in child-space form (MediaTransformation). EMU values are
  // the canonical placement source; pixel display values are resolved by the
  // editor extension from the same box.
  wpgGroup: () => ({
    wpgGroup: {
      transformation: { width: 100, height: 60 },
      children: [
        {
          type: "wps",
          transformation: {
            offset: { x: 0, y: 0 },
            width: 95250,
            height: 95250,
          },
          data: { children: ["member"], geometry: "rect" },
        },
      ],
    },
  }),

  // Passthrough branches. Fixtures with children exercise the run-catch-all
  // tag gate: a tagged branch carrying text/children/break keys must still
  // ride the verbatim atom, not get unwrapped as a plain run.
  bookmarkStart: () => ({ bookmarkStart: { id: 1, name: "bm" } }),
  bookmarkEnd: () => ({ bookmarkEnd: { id: 1 } }),
  bookmark: () => ({ bookmark: { name: "bm" } }),
  smartArt: () => ({ smartArt: { nodes: [], transformation: { width: 100, height: 60 } } }),
  math: () => ({ math: true }),
  symbolRun: () => ({ symbolRun: { char: "§" } }),
  footnoteReference: () => ({ footnoteReference: 1 }),
  endnoteReference: () => ({ endnoteReference: 1 }),
  commentRangeStart: () => ({ commentRangeStart: { id: 1 } }),
  commentRangeEnd: () => ({ commentRangeEnd: { id: 1 } }),
  commentReference: () => ({ commentReference: 1 }),
  comment: () => ({ comment: { author: "a", children: [{ text: "note" }] } }),
  object: () => ({ object: { shapeId: "_x0000_s1026" } }),
  pict: () => ({ pict: { vmlFallback: "<v:rect/>" } }),
  contentPart: () => ({ contentPart: { referenceId: "rId1" } }),
  proofErr: () => ({ proofErr: "spellStart" }),
  positionalTab: () => ({
    positionalTab: { alignment: "left", relativeTo: "margin", leader: "none" },
  }),
  permStart: () => ({ permStart: { id: 1 } }),
  permEnd: () => ({ permEnd: 1 }),
  moveFromRangeStart: () => ({ moveFromRangeStart: { id: 1, name: "mv" } }),
  moveFromRangeEnd: () => ({ moveFromRangeEnd: { id: 1 } }),
  moveToRangeStart: () => ({ moveToRangeStart: { id: 1, name: "mv" } }),
  moveToRangeEnd: () => ({ moveToRangeEnd: { id: 1 } }),
  movedFrom: () => ({
    movedFrom: { id: 1, author: "a", date: "2024-01-01T00:00:00Z", children: [] },
  }),
  movedTo: () => ({
    movedTo: { id: 1, author: "a", date: "2024-01-01T00:00:00Z", children: [] },
  }),
  moveFrom: () => ({
    moveFrom: { author: "a", date: "2024-01-01T00:00:00Z", name: "mv" },
  }),
  moveTo: () => ({ moveTo: { author: "a", date: "2024-01-01T00:00:00Z", name: "mv" } }),
  customXmlInsRangeStart: () => ({ customXmlInsRangeStart: { id: 1 } }),
  customXmlInsRangeEnd: () => ({ customXmlInsRangeEnd: 1 }),
  customXmlDelRangeStart: () => ({ customXmlDelRangeStart: { id: 1 } }),
  customXmlDelRangeEnd: () => ({ customXmlDelRangeEnd: 1 }),
  customXmlMoveFromRangeStart: () => ({ customXmlMoveFromRangeStart: { id: 1 } }),
  customXmlMoveFromRangeEnd: () => ({ customXmlMoveFromRangeEnd: 1 }),
  customXmlMoveToRangeStart: () => ({ customXmlMoveToRangeStart: { id: 1 } }),
  customXmlMoveToRangeEnd: () => ({ customXmlMoveToRangeEnd: 1 }),
  customXmlConflictInsRangeStart: () => ({
    customXmlConflictInsRangeStart: { id: 2, author: "a", date: "2024-01-01T00:00:00Z" },
  }),
  customXmlConflictInsRangeEnd: () => ({ customXmlConflictInsRangeEnd: 2 }),
  customXmlConflictDelRangeStart: () => ({
    customXmlConflictDelRangeStart: { id: 3, author: "a", date: "2024-01-01T00:00:00Z" },
  }),
  customXmlConflictDelRangeEnd: () => ({ customXmlConflictDelRangeEnd: 3 }),
  conflictIns: () => ({
    conflictIns: { id: 4, author: "a", children: [{ text: "conflict" }] },
  }),
  conflictDel: () => ({
    conflictDel: { id: 5, author: "a", children: [{ text: "conflict" }] },
  }),
  simpleField: () => ({ simpleField: { instruction: "PAGE" } }),
  formField: () => ({ formField: { name: "ff1" } }),
  complexField: () => ({ complexField: { instruction: "PAGE" } }),
  fieldMarker: () => ({ fieldMarker: { type: "end" } }),
  seqIdentifier: () => ({ seqIdentifier: "Figure" }),
  pageReference: () => ({ pageReference: { bookmarkId: "bm" } }),
  dir: () => ({ dir: { val: "ltr", children: ["body"] } }),
  bdo: () => ({ bdo: { val: "rtl", children: ["body"] } }),
  smartTag: () => ({ smartTag: { element: "ST", children: ["body"] } }),
  customXml: () => ({ customXml: { element: "CX", children: ["body"] } }),
  sdt: () => ({ sdt: { properties: { alias: "inline-sdt" }, children: ["body"] } }),
  subDoc: () => ({ subDoc: { data: "x" } }),
  unsupportedDrawing: () => ({
    unsupportedDrawing: {
      anchor: { name: "wp:inline" },
      anchorMode: "inline",
      graphicData: { name: "example:graphic" },
      graphicDataUri: "https://example.com/drawing",
    },
  }),
  rawXml: () => ({ rawXml: '<w:fldSimple instr="PAGE"/>' }),
};

type InlineEditable = {
  [
    K in keyof typeof PARAGRAPH_CHILD_DISPOSITIONS as (typeof PARAGRAPH_CHILD_DISPOSITIONS)[K] extends {
      editable: string;
    }
      ? K
      : never
  ]: {
    marker: string;
    probe: (out: ParagraphChild | undefined) => void;
  };
};

const INLINE_EDITABLE: InlineEditable = {
  picture: {
    marker: "image",
    probe: (out) => {
      const picture = (
        out as { picture: { type?: string; data?: Uint8Array; altText?: { name?: string } } }
      ).picture;
      expect(picture.type).toBe("png");
      expect(Array.from(picture.data ?? [])).toEqual(Array.from(PNG_BYTES));
      expect(picture.altText?.name).toBe("probe");
    },
  },
  hyperlink: {
    marker: "link",
    probe: (out) => {
      const hyperlink = (
        out as {
          hyperlink: { url?: string; tooltip?: string; children?: { text?: string }[] };
        }
      ).hyperlink;
      expect(hyperlink.url).toBe("https://example.com");
      expect(hyperlink.tooltip).toBe("probe");
      expect(hyperlink.children?.[0]?.text).toBe("link");
    },
  },
  insertion: {
    marker: "insertion",
    probe: (out) => {
      const insertion = (
        out as { insertion: { id?: number; author?: string; children?: { text?: string }[] } }
      ).insertion;
      expect(insertion.id).toBe(1);
      expect(insertion.author).toBe("a");
      expect(insertion.children?.[0]?.text).toBe("ins");
    },
  },
  deletion: {
    marker: "deletion",
    probe: (out) => {
      const deletion = (
        out as { deletion: { id?: number; author?: string; children?: { text?: string }[] } }
      ).deletion;
      expect(deletion.id).toBe(2);
      expect(deletion.author).toBe("a");
      expect(deletion.children?.[0]?.text).toBe("del");
    },
  },
  pageBreak: {
    marker: "pageBreak",
    probe: (out) => expect(out).toEqual({ pageBreak: true }),
  },
  columnBreak: {
    marker: "columnBreak",
    probe: (out) => expect(out).toEqual({ columnBreak: true }),
  },
  wpsShape: {
    marker: "wpsShape",
    probe: (out) => {
      const shape = (
        out as {
          wpsShape: {
            transformation?: { width?: number };
            children?: (string | { text?: string })[];
          };
        }
      ).wpsShape;
      expect(shape.transformation?.width).toBe(100);
      // the body paragraph collapses to the string shorthand.
      expect(shape.children?.[0]).toBe("box");
    },
  },
  chart: {
    marker: "chart",
    probe: (out) => {
      const chart = (out as { chart: { type?: string; series?: { values?: number[] }[] } }).chart;
      expect(chart.type).toBe("column");
      expect(chart.series?.[0]?.values).toEqual([120, 90]);
    },
  },
  wpgGroup: {
    marker: "wpgGroup",
    probe: (out) => {
      const group = (
        out as {
          wpgGroup: {
            transformation?: { width?: number };
            children?: { type?: string; data?: { children?: string[] } }[];
          };
        }
      ).wpgGroup;
      expect(group.transformation?.width).toBe(100);
      expect(group.children?.[0]?.type).toBe("wps");
      // the member body collapses back to the string shorthand.
      expect(group.children?.[0]?.data?.children?.[0]).toBe("member");
    },
  },
  sdt: {
    marker: "sdtInline",
    probe: (out) => {
      const sdt = (out as { sdt: { properties: { alias?: string }; children?: unknown[] } }).sdt;
      expect(sdt.properties.alias).toBe("inline-sdt");
      // The bare-string child resolves to a text node and compiles back a run.
      expect(sdt.children?.[0]).toEqual({ text: "body" });
    },
  },
};

describe("ParagraphChild dispositions", () => {
  for (const [tag, disposition] of Object.entries(PARAGRAPH_CHILD_DISPOSITIONS)) {
    it(`${tag} → ${JSON.stringify(disposition)}`, () => {
      const fixture = INLINE_FIXTURES[tag as keyof typeof INLINE_FIXTURES]();
      const { json, compiled } = roundTripInline(fixture);
      const types = collectTypes(json);
      const out = firstInline(compiled);
      if ("editable" in disposition) {
        const claim = INLINE_EDITABLE[tag as keyof typeof INLINE_EDITABLE];
        expect(
          types.has(claim.marker),
          `resolved doc must contain a ${claim.marker} node/mark`,
        ).toBe(true);
        claim.probe(out);
      } else {
        expect(types.has("inlinePassthrough"), "must ride the inline passthrough atom").toBe(true);
        expect(out).toEqual(fixture);
      }
    });
  }
});

// ── Run children passthrough ──

describe("run children passthrough", () => {
  for (const { tag, reason } of RUN_CHILDREN_PASSTHROUGH) {
    it(`keeps {${tag}} nested in a run (${reason})`, () => {
      const run: ParagraphChild = {
        text: "x",
        children: [{ [tag]: true } as NonNullable<RunOptions["children"]>[number]],
      };
      const { compiled } = roundTrip([{ paragraph: { children: [run] } }]);
      expect(JSON.stringify(compiled)).toContain(`"${tag}"`);
    });
  }

  it("keeps rule-owned children nested in a run (pageBreak inside children)", () => {
    const run: ParagraphChild = {
      text: "x",
      children: [{ pageBreak: true } as NonNullable<RunOptions["children"]>[number]],
    };
    const { compiled } = roundTrip([{ paragraph: { children: [run] } }]);
    expect(JSON.stringify(compiled)).toContain("pageBreak");
  });
});

describe("real-XML run marker round-trip", () => {
  it("preserves no-break and soft hyphens through the editor schema", () => {
    const source = generateDocumentSync({
      sections: [
        {
          children: [
            {
              paragraph: {
                children: [
                  { children: [{ text: "no" }, { noBreakHyphen: true }, { text: "break" }] },
                  { children: [{ text: "soft" }, { softHyphen: true }, { text: "hyphen" }] },
                  { children: [{ carriageReturn: true }] },
                ],
              },
            },
          ],
        },
      ],
    });
    const parsed = parseDocumentSync(new Uint8Array(source as Buffer));
    const resolved = resolveDocument(parsed, docxExtensions);
    expect(JSON.stringify(resolved)).toContain("noBreakHyphen");
    expect(JSON.stringify(resolved)).toContain("softHyphen");
    const editorDocument = getSchema(docxExtensions).nodeFromJSON(resolved).toJSON() as JSONContent;
    const compiled = compileDocument(editorDocument, docxExtensions);
    const generated = generateDocumentSync(compiled);
    const reparsed = parseDocumentSync(new Uint8Array(generated as Buffer));
    const children = reparsed.sections[0]?.children?.[0];
    const paragraphChild = children !== undefined && "paragraph" in children ? children : undefined;
    const runChildren = paragraphChild?.paragraph;

    expect(JSON.stringify(editorDocument)).toContain("noBreakHyphen");
    expect(JSON.stringify(editorDocument)).toContain("softHyphen");
    expect(JSON.stringify(runChildren)).toContain("noBreakHyphen");
    expect(JSON.stringify(runChildren)).toContain("softHyphen");
    expect(JSON.stringify(runChildren)).toContain("carriageReturn");
  });
});

// ── Real-XML auxiliary path ──

/**
 * The fixtures above are hand-written DocumentOptions — they prove the resolve
 * contract but can drift from what office-open's XML parse actually produces
 * (the hyperlink `url` field was read as `link` for exactly that reason). This
 * suite closes the loop through real XML: generate a binary, parse it back
 * with office-open, then run the docen resolve → compile legs on the PARSED
 * options — the shapes are canonical by construction.
 */
describe("real-XML round-trip (generateDocument → parseDocument)", { timeout: 20000 }, () => {
  function throughXml(children: SectionChild[]) {
    const binary = generateDocumentSync({ sections: [{ children }] });
    const parsed = parseDocumentSync(new Uint8Array(binary as Buffer));
    const json = resolveDocument(parsed, docxExtensions);
    return compileDocument(json, docxExtensions).sections[0].children;
  }

  it("heading paragraph survives real XML as a paragraph with heading attr", () => {
    const binary = generateDocumentSync({
      sections: [
        { children: [{ paragraph: { heading: "Heading2", children: [{ text: "chapter" }] } }] },
      ],
    });
    const json = resolveDocument(
      parseDocumentSync(new Uint8Array(binary as Buffer)),
      docxExtensions,
    );
    const block = json.content?.[0] as { type: string; attrs?: { heading?: string } };
    expect(block.type).toBe("paragraph");
    expect(block.attrs?.heading).toBe("Heading2");
    const compiled = compileDocument(json, docxExtensions).sections[0].children;
    const para = compiled[0] as {
      paragraph: { heading?: string; text?: string };
    };
    // The heading stays a paragraph node (a heading IS a paragraph); the
    // HeadingLevel pStyle rides on the `heading` attr through both legs.
    expect(para.paragraph.heading).toBe("Heading2");
    expect(para.paragraph.text).toBe("chapter");
  });

  it("a plain run keeps no paragraph properties as run formatting through real XML", () => {
    const [quote, shaded] = throughXml([
      { paragraph: { style: "Quote", children: ["quoted"] } },
      { paragraph: { shading: { type: "clear", fill: "FFFF00" }, children: ["shaded"] } },
    ]) as { paragraph: { style?: string; shading?: unknown; text?: string; children?: unknown } }[];
    // One plain run: no w:rStyle="Quote", w:shd or empty w:bdr copied onto it.
    expect(quote.paragraph).toMatchObject({ style: "Quote", text: "quoted" });
    expect(quote.paragraph.children).toBeUndefined();
    expect(shaded.paragraph).toMatchObject({ shading: { fill: "FFFF00" }, text: "shaded" });
    expect(shaded.paragraph.children).toBeUndefined();
  });

  it("hyperlink survives real XML with the editable link route", () => {
    const compiled = throughXml([
      {
        paragraph: {
          children: [{ hyperlink: { url: "https://example.com", children: [{ text: "link" }] } }],
        },
      },
    ]);
    const hyperlink = firstInline(compiled) as {
      hyperlink: { url?: string; children?: { text?: string }[] };
    };
    expect(hyperlink.hyperlink.url).toBe("https://example.com");
    expect(hyperlink.hyperlink.children?.[0]?.text).toBe("link");
  });

  it("picture survives real XML with the editable image route", () => {
    const compiled = throughXml([
      {
        paragraph: {
          children: [
            {
              picture: {
                type: "png",
                data: PNG_BYTES,
                transformation: { width: 100, height: 60 },
                altText: { name: "probe" },
              },
            },
          ],
        },
      },
    ]);
    const picture = firstInline(compiled) as {
      picture: { type?: string; altText?: { name?: string } };
    };
    expect(picture.picture.type).toBe("png");
    expect(picture.picture.altText?.name).toBe("probe");
  });

  it("oversized picture renders through the registry and survives JSON persistence", () => {
    // Above MEDIA_INLINE_LIMIT the resolve leg must hand out a registered
    // blob: URL (no megabyte base64 string in the attrs) and the compile leg
    // must recover the original bytes from the registry, untouched.
    const oversized = new Uint8Array(256 * 1024 + 1).fill(0x5a);
    const json = resolveDocument(
      parseDocumentSync(
        new Uint8Array(
          generateDocumentSync({
            sections: [
              {
                children: [
                  {
                    paragraph: {
                      children: [
                        {
                          picture: {
                            type: "png",
                            data: oversized,
                            transformation: { width: 100, height: 60 },
                          },
                        },
                      ],
                    },
                  },
                ],
              },
            ],
          }) as Buffer,
        ),
      ),
      docxExtensions,
    );
    const node = (
      json.content?.[0] as {
        content?: { type: string; attrs?: { src?: string; persistentSrc?: string } }[];
      }
    )?.content?.[0];
    expect(node?.type).toBe("image");
    expect(node?.attrs?.src?.startsWith("blob:")).toBe(true);
    expect(node?.attrs?.persistentSrc?.startsWith("data:image/png;base64,")).toBe(true);

    const compiled = compileDocument(json, docxExtensions).sections[0].children;
    const picture = firstInline(compiled) as { picture: { data?: Uint8Array } };
    expect(picture.picture.data).toStrictEqual(oversized);

    // A host that persists editor JSON loses the registry; the JSON-safe src
    // fallback must restore the same bytes on the next save.
    const restored = JSON.parse(JSON.stringify(json)) as typeof json;
    const persistedPicture = firstInline(
      compileDocument(restored, docxExtensions).sections[0].children,
    ) as { picture: { data?: Uint8Array } };
    expect(persistedPicture.picture.data).toStrictEqual(oversized);
  });

  it("table survives real XML with the editable table route", () => {
    const compiled = throughXml([
      {
        table: { rows: [{ cells: [{ children: [{ paragraph: { text: "cell" } }] }] }] },
      },
    ]);
    const table = (
      compiled[0] as {
        table: { rows: { cells: { children: { paragraph: string | { text?: string } }[] }[] }[] };
      }
    ).table;
    expect(table.rows).toHaveLength(1);
    expect(table.rows[0].cells[0].children[0].paragraph).toBe("cell");
  });

  it("tracked-change insertion survives real XML with the editable mark route", () => {
    const compiled = throughXml([
      {
        paragraph: {
          children: [
            {
              insertion: {
                id: 1,
                author: "a",
                date: "2024-01-01T00:00:00Z",
                children: [{ text: "ins" }],
              },
            },
          ],
        },
      },
    ]);
    const insertion = firstInline(compiled) as {
      insertion: { id?: number; author?: string; children?: { text?: string }[] };
    };
    expect(insertion.insertion.author).toBe("a");
    expect(insertion.insertion.children?.[0]?.text).toBe("ins");
  });
});
