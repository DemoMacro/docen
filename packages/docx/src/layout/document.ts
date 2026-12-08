// The docx adapter — projects office-open's DocumentOptions into
// @docen/layout's LayoutDoc. The PERSISTENCE model is the projection source
// (not the editor's Tiptap JSON subset): every body shape office-open can
// round-trip reaches the layout engine, and shapes the adapter cannot lay out
// yet (toc without cached entries, unsupported altChunk formats, rawXml) become
// placeholder boxes instead of silently vanishing. Transparent containers and
// supported alternative chunks remain in normal flow. Callers
// chain
// Tiptap JSON --compileDocument--> DocumentOptions --this--> LayoutDoc.
//
// Zero-DOM discipline is inherited from @docen/layout — this module is
// Node-safe (headless export) by construction.

import type {
  LayoutBlock,
  ProjectedColumns,
  ProjectedFlowBox,
  ProjectedLineNumbers,
  ProjectedPageBackground,
  ProjectedPageBorders,
  ProjectedPageFurniture,
  ProjectedPageNumbering,
} from "@docen/layout";
import { twipToPx } from "@docen/layout";
import type {
  DocumentOptions,
  ParagraphOptions,
  SectionChild,
  SectionPropertiesOptions,
} from "@office-open/docx";
import { parseDocumentSync } from "@office-open/docx";

import { themeColorsOf, themeFontsOf } from "../extensions/utils";
import { indexCharacterStyles } from "../style-cascade";
import type { MarkupDisplay, ProjectContext } from "./context";
import { isRecord, measureTwip, PLACEHOLDER_PX, type BodyParagraph, type Rec } from "./guards";
import { indexNumberings } from "./numbering";
import {
  inheritFurnitureSlots,
  projectChild,
  projectColumns,
  projectFlowBox,
  projectLineNumbers,
  projectPageBackground,
  projectPageBorders,
  projectPageFurniture,
  projectPageNumbering,
} from "./page";
import { projectParagraph } from "./paragraph";
import { projectTable } from "./table";

export { projectFlowBox } from "./page";

export interface ProjectedSection {
  blocks: LayoutBlock[];
  flow: ProjectedFlowBox;
  furniture: ProjectedPageFurniture;
  /** The section's page borders (w:pgBorders), absent when none. */
  pageBorders?: ProjectedPageBorders;
  /** The section's line numbering (w:lnNumType), absent when none. */
  lineNumbers?: ProjectedLineNumbers;
  /** The section's page numbering (w:pgNumType), absent when the section
   *  continues the previous one's decimal numbers. */
  pageNumbering?: ProjectedPageNumbering;
  /** The section's columns (w:cols), absent for a single-column section. */
  columns?: ProjectedColumns;
  /** The section break type (sectPr @w:type): a "continuous" section merges
   *  onto the previous section's flow instead of opening a fresh page. */
  type?: SectionPropertiesOptions["type"];
  /** Footnote id → definition blocks (absent when document has no footnotes). */
  footnoteDefinitions?: Map<number, readonly LayoutBlock[]>;
  /** Endnote id → definition blocks (absent when document has no endnotes). */
  endnoteDefinitions?: Map<number, readonly LayoutBlock[]>;
}

function projectNoteBlocks(
  children: readonly unknown[],
  ctx: ProjectContext,
  defaultStyle: string,
): LayoutBlock[] {
  const blocks: LayoutBlock[] = [];
  for (const child of children) {
    if (typeof child === "string") {
      blocks.push(projectParagraph({ text: child, style: defaultStyle }, ctx));
    } else if (isRecord(child)) {
      if ("paragraph" in child) {
        const p = child.paragraph;
        const pObj =
          typeof p === "string"
            ? { text: p, style: defaultStyle }
            : isRecord(p) && !p.style
              ? { ...p, style: defaultStyle }
              : p;
        blocks.push(projectParagraph(pObj as BodyParagraph, ctx));
      } else if ("table" in child) {
        const t = projectTable(child.table as never, ctx);
        if (t) blocks.push(t);
      } else {
        const pObj = !child.style ? { ...child, style: defaultStyle } : child;
        blocks.push(projectParagraph(pObj as BodyParagraph, ctx));
      }
    }
  }
  return blocks;
}

const CORE_PROPERTY_STORE_ID = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}";

function corePropertyValue(doc: DocumentOptions, propertyName: string): string | undefined {
  switch (propertyName) {
    case "title":
      return doc.title;
    case "subject":
      return doc.subject;
    case "creator":
      return doc.creator;
    case "keywords":
      return doc.keywords;
    case "description":
      return doc.description;
    case "lastModifiedBy":
      return doc.lastModifiedBy;
    case "lastPrinted":
      return doc.lastPrinted;
    case "category":
      return doc.category;
    case "contentStatus":
      return doc.contentStatus;
    case "contentType":
      return doc.contentType;
    case "identifier":
      return doc.identifier;
    case "language":
      return doc.language;
    case "version":
      return doc.version;
    case "application":
      return doc.application;
    case "printedBy":
      return doc.printedBy;
    case "revision":
      return doc.revision == null ? undefined : String(doc.revision);
    default:
      return undefined;
  }
}

function dataBoundParagraphs(
  doc: DocumentOptions,
  child: Extract<SectionChild, { sdt: unknown }>,
): SectionChild[] | undefined {
  const binding = child.sdt.properties.dataBinding ?? child.sdt.properties.w15DataBinding;
  if (binding?.storeItemID.toUpperCase() !== CORE_PROPERTY_STORE_ID) return undefined;
  const propertyName = binding.xpath
    .split(/[/@]/)
    .filter(Boolean)
    .at(-1)
    ?.split(":")
    .at(-1)
    ?.replace(/\[.*\]$/, "");
  const value = propertyName == null ? undefined : corePropertyValue(doc, propertyName);
  if (value == null) return undefined;
  const lines = value.split(/\r\n|\n|\r/);
  if (child.sdt.properties.text?.multiLine === true) {
    return lines.map((line) => ({ paragraph: { text: line } }));
  }
  return [{ paragraph: { text: lines.join(" ") } }];
}

function resolveDataBoundSdt(
  children: readonly SectionChild[],
  doc: DocumentOptions,
): SectionChild[] {
  const resolved: SectionChild[] = [];
  for (const child of children) {
    if ("sdt" in child) {
      const bound = dataBoundParagraphs(doc, child);
      if (bound) {
        resolved.push(...bound);
        continue;
      }
    }
    resolved.push(child);
  }
  return resolved;
}

/** Project a full DocumentOptions into the engine's input: one
 *  {@link ProjectedSection} per document section plus the page background
 *  (document-wide). Sections paginate in order — see
 *  `layoutFlowSections` in @docen/layout. `markup` applies Word's Display for
 *  Review state to the tracked-changes projection (omitted = all marks show);
 *  `showFieldCodes` projects every field as its instruction text (Alt+F9). */
export function projectDocument(
  doc: DocumentOptions,
  markup?: MarkupDisplay,
  showFieldCodes?: boolean,
): {
  sections: ProjectedSection[];
  background?: ProjectedPageBackground;
} {
  const ctx: ProjectContext = {
    styles: doc.styles,
    characterStyles: indexCharacterStyles(doc.styles),
    numberings: indexNumberings(doc.numbering),
    themeFonts: themeFontsOf(
      doc.theme?.fontScheme,
      doc.settings?.themeFontLang?.eastAsia ?? "zh-CN",
    ),
    themeColors: themeColorsOf(doc.theme?.colorScheme),
    formatScheme: doc.theme?.formatScheme,
    listCounters: new Map(),
    openComments: new Set(),
    footnoteOrdinals: new Map(),
    endnoteOrdinals: new Map(),
    ...(markup ? { markup } : {}),
    ...(showFieldCodes ? { showFieldCodes: true } : {}),
    // The document-wide tab grid (w:defaultTabStop, twips); Word's 720 default
    // applies when settings omit it (the engine carries that fallback).
    defaultTabStopPx:
      measureTwip(doc.settings?.defaultTabStop) != null &&
      measureTwip(doc.settings?.defaultTabStop)! > 0
        ? twipToPx(measureTwip(doc.settings?.defaultTabStop)!)
        : undefined,
  };
  const sectionBlocks = (doc.sections ?? []).map((section) => {
    const blocks: LayoutBlock[] = [];
    ctx.pageGeometry = projectFlowBox(section.properties, {
      gutterAtTop: doc.settings?.gutterAtTop,
      mirrorMargins: doc.settings?.mirrorMargins,
    });
    for (const child of deletedParagraphMarksMerged(
      resolveDataBoundSdt(section.children ?? [], doc),
      ctx,
    )) {
      const block =
        "altChunk" in child &&
        child.altChunk.contentType ===
          "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
          ? projectEmbeddedDocument(child.altChunk.data, markup, showFieldCodes)
          : projectChild(child, ctx);
      if (Array.isArray(block)) blocks.push(...block);
      else if (block) blocks.push(block);
    }
    return blocks;
  });

  const footnoteDefinitions = new Map<number, readonly LayoutBlock[]>();
  for (const note of doc.footnotes ?? []) {
    if (note.id == null) continue;
    const ordinal = ctx.footnoteOrdinals.get(note.id) ?? note.id;
    const noteCtx: ProjectContext = { ...ctx, currentNoteOrdinal: ordinal };
    const noteBlocks = projectNoteBlocks(note.children ?? [], noteCtx, "FootnoteText");
    footnoteDefinitions.set(note.id, noteBlocks);
  }

  const endnoteDefinitions = new Map<number, readonly LayoutBlock[]>();
  for (const note of doc.endnotes ?? []) {
    if (note.id == null) continue;
    const ordinal = ctx.endnoteOrdinals.get(note.id) ?? note.id;
    const noteCtx: ProjectContext = { ...ctx, currentNoteOrdinal: ordinal };
    const noteBlocks = projectNoteBlocks(note.children ?? [], noteCtx, "EndnoteText");
    endnoteDefinitions.set(note.id, noteBlocks);
  }

  const fnDefs = footnoteDefinitions.size > 0 ? footnoteDefinitions : undefined;
  const enDefs = endnoteDefinitions.size > 0 ? endnoteDefinitions : undefined;

  // Word: a section without a header/footer reference shows the previous
  // section's — carry the effective slots forward so projection, page insets
  // and story bands all see the linked content.
  let prevHeaders: ReturnType<typeof inheritFurnitureSlots>;
  let prevFooters: ReturnType<typeof inheritFurnitureSlots>;
  type SectionMarkParagraph = Extract<LayoutBlock, { kind: "paragraph" }>;
  let carriedSectionMark: SectionMarkParagraph | undefined;
  const sections: ProjectedSection[] = (doc.sections ?? []).map((section, i) => {
    const headers = inheritFurnitureSlots(section.headers, prevHeaders);
    const footers = inheritFurnitureSlots(section.footers, prevFooters);
    prevHeaders = headers;
    prevFooters = footers;
    const blocks = sectionBlocks[i] ?? [];
    if (carriedSectionMark) {
      blocks.unshift({ ...carriedSectionMark });
      carriedSectionMark = undefined;
    }
    // A non-final section's last paragraph carries the sectPr — Word paints
    // its mark row as "─────分节符(下一页)─────". The final section's sectPr
    // rides the body's end (no paragraph holds it) and shows no mark.
    const last = blocks[blocks.length - 1];
    const nextType = doc.sections?.[i + 1]?.properties?.type;
    const endType: ProjectedSection["type"] | true =
      nextType === "continuous" || nextType === "evenPage" || nextType === "oddPage"
        ? nextType
        : true;
    // A section-carrying paragraph split around a trailing page break leaves
    // its break atom as the projected last block. Word still paints the
    // paragraph mark on the next page before the following continuous section
    // content, so restore that otherwise-dropped row.
    if (i < (doc.sections?.length ?? 0) - 1 && last?.kind === "pageBreak") {
      const sectionParagraph = blocks[blocks.length - 2];
      carriedSectionMark =
        sectionParagraph?.kind === "paragraph"
          ? {
              ...sectionParagraph,
              inline: [],
              spacing: {
                ...(sectionParagraph.spacing?.lineHeight
                  ? { lineHeight: sectionParagraph.spacing.lineHeight }
                  : {}),
                beforePx: 0,
                afterPx: 0,
              },
              sectionEnd: endType,
            }
          : {
              kind: "paragraph",
              inline: [],
              spacing: { beforePx: 0, afterPx: 0 },
              widowControl: true,
              sectionEnd: endType,
            };
    }
    if (i < (doc.sections?.length ?? 0) - 1 && last?.kind === "paragraph") {
      // The mark row names the break type (Word: "分节符(连续)") — nextPage
      // collapses to true, the painter's default label.
      const type = endType === true ? undefined : endType;
      // A continuous break's empty mark row joins the following flow; its own
      // spacing must not insert a band between the two sections.
      const beforeMark = blocks[blocks.length - 2];
      if (type === "continuous") {
        if (beforeMark?.kind === "paragraph") {
          beforeMark.spacing = {
            ...(beforeMark.spacing?.lineHeight
              ? { lineHeight: beforeMark.spacing.lineHeight }
              : {}),
            beforePx: beforeMark.spacing?.beforePx ?? 0,
            afterPx: 0,
          };
        }
        last.spacing = {
          ...(last.spacing?.lineHeight ? { lineHeight: last.spacing.lineHeight } : {}),
          beforePx: last.spacing?.beforePx ?? 0,
          afterPx: 0,
        };
      }
      last.sectionEnd =
        type === "continuous" || type === "evenPage" || type === "oddPage" ? type : true;
    }
    return {
      blocks,
      flow: {
        ...projectFlowBox(section.properties, doc.settings),
        // settings.xml compat: cell lines join the section's grid only when
        // the document declares w:adjustLineHeightInTable.
        adjustLinesInTable:
          typeof doc.settings?.compatibility === "object" &&
          doc.settings.compatibility.adjustLineHeightInTable === true,
      },
      furniture: projectPageFurniture({ ...section, headers, footers }, doc),
      pageBorders: projectPageBorders(section.properties, ctx.themeColors),
      lineNumbers: projectLineNumbers(section.properties),
      pageNumbering: projectPageNumbering(section.properties),
      columns: projectColumns(section.properties),
      type: section.properties?.type,
      footnoteDefinitions: fnDefs,
      endnoteDefinitions: enDefs,
    };
  });
  if (sections.length === 0) {
    sections.push({
      blocks: [],
      flow: projectFlowBox(undefined),
      furniture: projectPageFurniture(undefined, doc),
      pageBorders: undefined,
      lineNumbers: undefined,
      columns: undefined,
    });
  }

  if (doc.settings?.endnoteProperties?.pos !== "sectEnd" && endnoteDefinitions.size > 0) {
    const separator = doc.endnoteSeparators?.separator;
    const separatorBlocks = separator
      ? projectNoteBlocks(separator.children, ctx, "EndnoteText")
      : [];
    const noteBlocks = [...endnoteDefinitions.entries()]
      .sort(
        ([left], [right]) =>
          (ctx.endnoteOrdinals.get(left) ?? left) - (ctx.endnoteOrdinals.get(right) ?? right),
      )
      .flatMap(([, blocks]) => blocks);
    sections.at(-1)!.blocks.push(...separatorBlocks, ...noteBlocks);
  }

  return { sections, background: projectPageBackground(doc, ctx.themeColors) };
}

function projectEmbeddedDocument(
  data: Uint8Array | string,
  markup?: MarkupDisplay,
  showFieldCodes?: boolean,
): LayoutBlock[] | LayoutBlock {
  const bytes = typeof data === "string" ? new TextEncoder().encode(data) : data;
  let document: DocumentOptions;
  try {
    document = parseDocumentSync(bytes);
  } catch {
    return { kind: "placeholder", heightPx: PLACEHOLDER_PX, label: "altChunk" };
  }
  return projectDocument(document, markup, showFieldCodes).sections.flatMap(
    (section) => section.blocks,
  );
}

/** A tracked deletion on the paragraph mark removes that paragraph boundary.
 *  Keep the marked paragraph's visible content, but let the following
 *  paragraph own the merged block; "original" intentionally restores the old
 *  boundary. */
function deletedParagraphMarksMerged(
  children: readonly SectionChild[],
  ctx: ProjectContext,
): SectionChild[] {
  const resolved: SectionChild[] = [];
  let pending: { options: ParagraphOptions } | undefined;
  for (const child of children) {
    const paragraph =
      "paragraph" in child && isRecord(child.paragraph) ? child.paragraph : undefined;
    if (paragraph && pending) {
      paragraph.children = [
        ...(Array.isArray(pending.options.children) ? pending.options.children : []),
        ...(Array.isArray(paragraph.children) ? paragraph.children : []),
      ];
      pending = undefined;
    }
    const mark = paragraph && isRecord(paragraph.run) ? paragraph.run.deletion : undefined;
    if (paragraph && isRecord(mark) && deletionShown(ctx.markup, mark)) {
      pending = { options: paragraph };
      continue;
    }
    if (paragraph == null && pending) resolved.push({ paragraph: pending.options });
    pending = undefined;
    resolved.push(child);
  }
  if (pending) resolved.push({ paragraph: pending.options });
  return resolved;
}

function deletionShown(markup: MarkupDisplay | undefined, mark: Rec): boolean {
  const view = markup?.view ?? "all";
  if (view === "simple" || view === "none") return true;
  const authors = markup?.authors;
  if (!authors || authors.length === 0) return view === "all";
  return authors.includes(typeof mark.author === "string" ? mark.author : "");
}
