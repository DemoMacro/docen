import type { TableCellOptions, TableRowMarkerChild } from "@office-open/docx";
import type { JSONContent } from "@tiptap/core";
import { Node } from "@tiptap/core";

import { attrNative, docxTableCellAttrs, type DocxAttrSpec, type UnionKeys } from "./utils";

/**
 * Table cell node with nested office-open attrs — fully custom (no upstream
 * table extension): attrs mirror TableCellOptions directly
 * (columnSpan/verticalMerge/width and every TableCellPropertiesOptions key),
 * so the OOXML grid shape IS the PM shape. renderDocx/parseDocx are plain
 * pass-throughs (no vMerge↔rowspan rebuild, no px colwidth↔twip conversion);
 * the layout engine expands verticalMerge into rowspan at the single
 * projection point.
 */

// ── DOCX serialization (near-identity) ──

/** Structural keys DocxManager owns; everything else passes through. */
const SKIP_KEYS = new Set(["children"]);

export function renderDocx(node: JSONContent): Record<string, unknown> {
  const attrs = (node.attrs ?? {}) as Record<string, unknown>;
  const opts: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(attrs)) {
    if (SKIP_KEYS.has(key)) continue;
    if (value !== null && value !== undefined) opts[key] = value;
  }
  return opts;
}

export function parseDocx(opts: TableCellOptions): Record<string, unknown> {
  const attrs: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(opts)) {
    if (key === "rowSpan" || key === "children" || key === "text" || key === "cellProperties")
      continue;
    attrs[key] = value ?? null;
  }
  return attrs;
}

// ── Extension ──

/** The entries of a row's `cells` that are not cells: an SDT or customXml
 *  wrapping cells, and bookmark/comment/permission markers between cells.
 *  resolveTable carries each entry as a tableCell node, so the node declares
 *  these keys too, or the editor schema drops them and the saved file loses
 *  them. */
const docxTableCellEntryAttrs = {
  sdt: attrNative(),
  customXml: attrNative(),
  commentRangeStart: attrNative(),
  commentRangeEnd: attrNative(),
  bookmarkStart: attrNative(),
  bookmarkEnd: attrNative(),
  permStart: attrNative(),
  permEnd: attrNative(),
} satisfies Record<"sdt" | "customXml" | UnionKeys<TableRowMarkerChild>, DocxAttrSpec>;

export const TableCell = Node.create({
  name: "tableCell",
  // A cell is a SectionChild[] block stream (like a section body or a
  // header/footer slot): paragraphs, nested tables, lists — isolating so
  // selections never straddle the cell boundary.
  content: "block+",
  isolating: true,

  addAttributes() {
    return { ...docxTableCellAttrs(), ...docxTableCellEntryAttrs };
  },

  parseHTML() {
    return [
      {
        tag: "td",
        // The HTML colspan surfaces as the OOXML columnSpan. An HTML rowspan
        // (the expanded form) has no single-cell vMerge equivalent — dropped.
        getAttrs: (el) => {
          const span = Number((el as HTMLElement).getAttribute("colspan"));
          return Number.isInteger(span) && span > 1 ? { columnSpan: span } : {};
        },
      },
      // A <th> is a header cell — Word models header-ness as the ROW's
      // tblHeader, so both tags resolve to the same node.
      { tag: "th" },
    ];
  },

  renderDocx,
  parseDocx,
});
