import type {
  TableMarkerChild,
  TableRowOptions,
  TableRowPropertiesOptions,
} from "@office-open/docx";
import type { JSONContent } from "@tiptap/core";
import { Node } from "@tiptap/core";

import { attrNative, cssToTwip, type DocxAttrSpec, type UnionKeys } from "./utils";

/**
 * Table row node with nested office-open attrs — fully custom (no upstream
 * table extension).
 *
 * Attrs mirror TableRowPropertiesOptionsBase (cantSplit/tableHeader/hidden as
 * booleans; height as a nested { value, rule } object; cellSpacing as a native
 * value; widthBefore/widthAfter as TableWidthProperties; etc.). DOCX round-trip
 * is near-identity: renderDocx/parseDocx pass attrs through (omitting the
 * `cells` structural key that DocxManager owns). CSS conversion happens only
 * in parseHTML (paste input).
 */

// ── DOCX serialization (near-identity: attrs mirror TableRowPropertiesOptionsBase) ──

/** Structural keys filled by DocxManager (compileTableNode). */
const SKIP_KEYS = new Set(["cells"]);

export function renderDocx(node: JSONContent): Partial<TableRowPropertiesOptions> {
  const attrs = (node.attrs ?? {}) as Record<string, unknown>;
  const opts: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(attrs)) {
    if (SKIP_KEYS.has(key)) continue;
    if (value !== null && value !== undefined) opts[key] = value;
  }
  return opts;
}

export function parseDocx(opts: TableRowOptions): Record<string, unknown> {
  const attrs: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(opts)) {
    if (SKIP_KEYS.has(key)) continue;
    attrs[key] = value ?? null;
  }
  return attrs;
}

// ── Extension ──

/** The attr key set the tableRow node declares — the full
 *  TableRowPropertiesOptions (Base + row-level track-change markers). The
 *  satisfies guard turns keyof drift into a compile error (same contract as
 *  docxParagraphAttrs in utils.ts). */
const docxTableRowAttrs = {
  // height: nested { value (twips), rule (HeightRule) } — parsed from CSS where possible
  height: {
    default: null,
    rendered: false,
    parseHTML: (el: HTMLElement) => {
      const css = el.style.height || el.getAttribute("height") || "";
      const twips = cssToTwip(css);
      return twips != null ? { value: twips, rule: "atLeast" } : null;
    },
  },

  // Scalar OOXML row properties (stored verbatim; no CSS equivalent)
  cantSplit: attrNative(),
  rowProperties: attrNative(),
  tableHeader: attrNative(),
  tableHeaderRaw: attrNative(),
  hidden: attrNative(),
  divId: attrNative(),
  // NOTE gridAfter/widthAfter: declared for round-trip fidelity, but
  // resolveTable deletes them when it rebuilds the trailing placeholder cells
  // they describe (an equivalent rewrite — see table.ts resolveTable).
  gridBefore: attrNative(),
  gridAfter: attrNative(),
  rowAlignment: attrNative(),
  cnfStyle: attrNative(),
  cellSpacing: attrNative(),
  widthBefore: attrNative(),
  widthAfter: attrNative(),
  // Row-level track-change markers (w:ins/w:del/w:trPrChange).
  insertion: attrNative(),
  deletion: attrNative(),
  revision: attrNative(),
} satisfies Record<keyof TableRowPropertiesOptions, DocxAttrSpec>;

/** The rest of what office-open keeps on a `table.rows` entry: w:tblPrEx, and
 *  the entries that are not rows (an SDT or customXml wrapping rows, and
 *  bookmark/comment/move-range markers between rows). resolveTable carries
 *  each entry as a tableRow node, so the node declares these keys too, or the
 *  editor schema drops them and the saved file loses them. */
const docxTableRowEntryAttrs = {
  propertyExceptions: attrNative(),
  sdt: attrNative(),
  customXml: attrNative(),
  commentRangeStart: attrNative(),
  commentRangeEnd: attrNative(),
  bookmarkStart: attrNative(),
  bookmarkEnd: attrNative(),
  moveFromRangeStart: attrNative(),
  moveFromRangeEnd: attrNative(),
  moveToRangeStart: attrNative(),
  moveToRangeEnd: attrNative(),
} satisfies Record<
  "propertyExceptions" | "sdt" | "customXml" | UnionKeys<TableMarkerChild>,
  DocxAttrSpec
>;

export const TableRow = Node.create({
  name: "tableRow",
  content: "tableCell+",

  addAttributes() {
    return { ...docxTableRowAttrs, ...docxTableRowEntryAttrs };
  },

  parseHTML() {
    return [{ tag: "tr" }];
  },

  renderDocx,
  parseDocx,
});
