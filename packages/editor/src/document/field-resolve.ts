/**
 * The pagination feedback pass — resolve field atoms against the pages they
 * actually landed on. Runs after every layout: the walk visits each page's
 * flow items (footnote areas included), reads the field descriptor carried by
 * the laid inline atoms, and writes the resolved value back:
 *
 * - `resolved` always holds the live value (paint prefers it over the cache).
 * - `text` is rewritten for non-numbering fields so the measurement follows
 *   the value (Word measures the field result). A rewrite reports
 *   `textChanged`, and the orchestrator re-lays the same projected blocks —
 *   bounded at a few passes; dynamic PAGE/NUMPAGES atoms keep their measuring
 *   placeholder (their value is a function of the very pagination a rewrite
 *   would move).
 *
 * Edges walk paragraphs/table cells/groups; an atom seen twice on a page (a
 * split slice shares its inline array) resolves once.
 */

import {
  computePageNumberOffsets,
  type FlowPage,
  type LaidOutBlock,
  type LaidOutStackItem,
  type ProjectedPageFurniture,
  type ProjectedPageNumbering,
} from "@docen/layout";
import type { StylesOptions } from "@office-open/docx";

import {
  evaluateField,
  instructionName,
  LIVE_FIELD_NAMES,
  styleRefKey,
  type FieldContext,
  type FieldFrame,
  type StyleRefValue,
} from "./fields";

interface FurnitureSlot {
  stack: readonly LaidOutStackItem[];
}

interface PageFieldSection {
  pageNumbering?: ProjectedPageNumbering;
  furniture?: ProjectedPageFurniture;
  furnitureLaid?: {
    header: readonly (FurnitureSlot | undefined)[];
    footer: readonly (FurnitureSlot | undefined)[];
  };
}

export function styleRefAliasesOf(
  styles: StylesOptions | undefined,
): Map<string, readonly string[]> {
  const aliases = new Map<string, readonly string[]>(
    Array.from({ length: 9 }, (_, index) => {
      const level = String(index + 1);
      return [`Heading${level}`, [level, `Heading ${level}`]] as const;
    }),
  );
  const add = (id: string, name: unknown, names: unknown): void => {
    const values = [
      ...(aliases.get(id) ?? []),
      ...(typeof name === "string" ? [name] : []),
      ...(typeof names === "string" ? names.split(",").map((value) => value.trim()) : []),
    ].filter(Boolean);
    if (values.length > 0) aliases.set(id, values);
  };

  for (const style of styles?.paragraphStyles ?? []) add(style.id, style.name, style.aliases);
  for (const style of styles?.characterStyles ?? []) add(style.id, style.name, style.aliases);
  for (const [key, value] of Object.entries(styles?.default ?? {})) {
    if (key === "document" || key === "language" || !value || typeof value !== "object") continue;
    const name = "name" in value ? value.name : undefined;
    const names = "aliases" in value ? value.aliases : undefined;
    add(key.charAt(0).toUpperCase() + key.slice(1), name, names);
  }
  return aliases;
}

/** One page slice of the pagination result handed to the resolver. */
export interface PageFieldContext {
  /** 0-based physical page index. */
  pageIndex: number;
  /** 1-based displayed page number (the section's w:pgNumType restart applied). */
  pageNumber: number;
  /** Total pages in the document. */
  pageCount: number;
  /** 1-based section number. */
  section: number;
  /** Total pages in this page's section. */
  sectionPages: number;
  /** The section's w:numFmt token (absent = decimal). */
  pageFormat?: string;
  /** The current page's style text used by STYLEREF. */
  styleRefs?: ReadonlyMap<string, StyleRefValue>;
  /** The full list number of the paragraph containing the field. */
  paragraphNumberFull?: string;
  /** The same number with literal level text removed for STYLEREF \\t. */
  paragraphNumberFullWithoutText?: string;
}

export interface PageFieldResolution {
  /** Pages whose atoms gained a different `resolved`/`text`. */
  changedPages: number[];
  /** Whether any measured text was rewritten (the caller re-lays). */
  textChanged: boolean;
}

/** One page of the resolve walk as the evaluator's FieldFrame. */
export const frameOfPage = (page: PageFieldContext): FieldFrame => ({
  page: page.pageNumber,
  pageCount: page.pageCount,
  section: page.section,
  sectionPages: page.sectionPages,
  ...(page.pageFormat ? { pageFormat: page.pageFormat } : {}),
});

/** The render pass's resolver policy: only the live numbering fields resolve,
 *  and nothing resolves under the field-code display (Alt+F9) — code atoms
 *  must keep their instruction text so paint shows the code, and the pass must
 *  not churn layouts for a view that is pure presentation. */
export function liveFieldResolver(
  base: Omit<FieldContext, "frame" | "sequences">,
  showFieldCodes: boolean,
): (instruction: string, page: PageFieldContext) => string | null {
  if (showFieldCodes) return () => null;
  return (instruction, page) =>
    LIVE_FIELD_NAMES.has(instructionName(instruction))
      ? evaluateField(instruction, {
          ...base,
          frame: frameOfPage(page),
          styleRefs: page.styleRefs,
          currentParagraphNumberFull: page.paragraphNumberFull,
          currentParagraphNumberFullWithoutText: page.paragraphNumberFullWithoutText,
        })
      : null;
}

export interface BoundedPageFieldResolution {
  pages: FlowPage[];
  sectionOfPage: number[];
  /** Pages whose painted field values changed in the final pass. */
  dirty?: number[];
  /** Resolve passes run (1 when the first pass was stable). */
  passes: number;
}

/** Drive the bounded resolve/re-lay loop: resolve, and when a resolution
 *  rewrote measured text, `relayout` the same projected blocks and resolve
 *  again — at most `maxPasses` times, so a value/pagination oscillation
 *  terminates (the last resolution wins). Numbering fields whose atoms keep
 *  their measuring placeholder never report `textChanged`, so the common case
 *  is a single pass. */
export function resolvePageFieldsBounded(
  pages: FlowPage[],
  sections: readonly PageFieldSection[],
  sectionOfPage: number[],
  resolve: (instruction: string, page: PageFieldContext) => string | null | undefined,
  relayout: () => { pages: FlowPage[]; sectionOfPage: number[] },
  maxPasses = 3,
  styleAliases: ReadonlyMap<string, readonly string[]> = new Map(),
): BoundedPageFieldResolution {
  let currentPages = pages;
  let currentSections = sectionOfPage;
  for (let pass = 1; ; pass++) {
    const outcome = resolvePageFields(
      currentPages,
      sections,
      currentSections,
      resolve,
      styleAliases,
    );
    if (!outcome.textChanged || pass >= maxPasses) {
      return {
        pages: currentPages,
        sectionOfPage: currentSections,
        dirty: outcome.changedPages,
        passes: pass,
      };
    }
    const next = relayout();
    currentPages = next.pages;
    currentSections = next.sectionOfPage;
  }
}

/** Resolve every field atom of the laid flow against its page. `resolve`
 *  returns the value or null/undefined when this page/context cannot provide
 *  one (the atom keeps its cache). */
export function resolvePageFields(
  pages: readonly FlowPage[],
  sections: readonly PageFieldSection[],
  sectionOfPage: readonly number[],
  resolve: (instruction: string, page: PageFieldContext) => string | null | undefined,
  styleAliases: ReadonlyMap<string, readonly string[]> = new Map(),
): PageFieldResolution {
  const offsets = computePageNumberOffsets(sections, sectionOfPage);
  const sectionPages = new Map<number, number>();
  for (const section of sectionOfPage)
    sectionPages.set(section, (sectionPages.get(section) ?? 0) + 1);
  const changed = new Set<number>();
  let textChanged = false;
  let previousStyleRefs = new Map<string, StyleRefValue>();
  const sharedFields = new Set<unknown>();

  const addStyleText = (refs: Map<string, StyleRefValue>, block: LaidOutBlock): void => {
    const pending: LaidOutBlock[] = [block];
    while (pending.length > 0) {
      const current = pending.pop()!;
      if (current.kind === "paragraph") {
        const keysFor = (styleId: string): string[] => [
          styleId,
          ...(styleAliases.get(styleId) ?? []),
        ];
        const setStyleText = (
          styleId: string,
          text: string,
          number: string | undefined,
          fullNumber: string | undefined,
          fullNumberWithoutText: string | undefined,
        ): void => {
          for (const key of keysFor(styleId)) {
            const normalized = styleRefKey(key);
            const previous = refs.get(normalized);
            refs.set(normalized, {
              first: previous?.first ?? text,
              last: text,
              firstNumber: previous ? previous.firstNumber : (number ?? null),
              lastNumber: number ?? null,
              firstFullNumber: previous ? previous.firstFullNumber : (fullNumber ?? null),
              lastFullNumber: fullNumber ?? null,
              firstFullNumberWithoutText: previous
                ? previous.firstFullNumberWithoutText
                : (fullNumberWithoutText ?? null),
              lastFullNumberWithoutText: fullNumberWithoutText ?? null,
            });
          }
        };
        for (const line of current.lines) {
          for (const item of line.items) {
            if (item.kind !== "text") continue;
            const inline = current.inline[item.inlineIndex];
            if (inline?.kind !== "text" || inline.synthetic === true || !item.text) continue;
            for (const id of [current.styleId, inline.style.styleId]) {
              if (!id) continue;
              setStyleText(
                id,
                item.text,
                id === current.styleId ? current.paragraphNumber : undefined,
                id === current.styleId ? current.paragraphNumberFull : undefined,
                id === current.styleId ? current.paragraphNumberFullWithoutText : undefined,
              );
            }
          }
        }
        continue;
      }
      if (current.kind === "table") {
        for (let rowIndex = current.rows.length - 1; rowIndex >= 0; rowIndex--) {
          const row = current.rows[rowIndex]!;
          for (let cellIndex = row.cells.length - 1; cellIndex >= 0; cellIndex--) {
            const cell = row.cells[cellIndex]!;
            for (let itemIndex = cell.stack.length - 1; itemIndex >= 0; itemIndex--) {
              pending.push(cell.stack[itemIndex]!.block);
            }
          }
        }
        continue;
      }
      if (current.kind === "group") {
        for (let index = current.children.length - 1; index >= 0; index--) {
          pending.push(current.children[index]!.block);
        }
      }
    }
  };

  const pageStyleRefs = pages.map((page) => {
    const refs = new Map<string, StyleRefValue>();
    for (const item of page.items) addStyleText(refs, item.block);
    return refs;
  });
  const followingStyleRefs: Map<string, StyleRefValue>[] = Array.from(
    { length: pages.length },
    () => new Map(),
  );
  const nextStyleRefs = new Map<string, StyleRefValue>();
  for (let index = pages.length - 1; index >= 0; index -= 1) {
    followingStyleRefs[index] = new Map(nextStyleRefs);
    for (const [key, value] of pageStyleRefs[index]!) nextStyleRefs.set(key, value);
  }

  const furnitureSlot = (
    section: PageFieldSection,
    pageIndex: number,
    sectionIndex: number,
  ): number => {
    const furniture = section.furniture;
    if (!furniture) return 0;
    const firstPage = sectionOfPage.findIndex((value) => value === sectionIndex);
    const localPage = firstPage < 0 ? 0 : pageIndex - firstPage;
    if (localPage === 0 && furniture.titlePage) return 1;
    if ((pageIndex + 1) % 2 === 0 && furniture.evenAndOddHeaders) return 2;
    if (
      (pageIndex + 1) % 2 === 1 &&
      furniture.evenAndOddHeaders &&
      (furniture.oddHeader !== undefined || furniture.oddFooter !== undefined)
    )
      return 3;
    return 0;
  };

  const visit = (
    block: LaidOutBlock,
    pageIndex: number,
    page: PageFieldContext,
    seen: Set<unknown>,
    shared = false,
  ): void => {
    const pending: LaidOutBlock[] = [block];
    while (pending.length > 0) {
      const current = pending.pop()!;
      if (current.kind === "paragraph") {
        for (const line of current.lines) {
          for (const item of line.items) {
            const inline = current.inline[item.inlineIndex];
            if (!inline || inline.kind !== "text" || !inline.instruction || seen.has(inline))
              continue;
            seen.add(inline);
            if (
              shared &&
              instructionName(inline.instruction) === "STYLEREF" &&
              !sharedFields.has(inline)
            ) {
              sharedFields.add(inline);
              for (const resolvedPage of inline.resolvedByPage?.keys() ?? []) {
                if (resolvedPage < pages.length) changed.add(resolvedPage);
              }
              inline.resolvedByPage?.clear();
              inline.resolved = undefined;
            }
            const fieldPage = {
              ...page,
              paragraphNumberFull: current.paragraphNumberFull,
              paragraphNumberFullWithoutText: current.paragraphNumberFullWithoutText,
            };
            const value = resolve(inline.instruction, fieldPage);
            if (value == null) continue;
            if (shared) {
              if (!sharedFields.has(inline)) {
                sharedFields.add(inline);
                inline.resolvedByPage?.clear();
                inline.resolved = undefined;
              }
              const resolvedByPage = inline.resolvedByPage ?? new Map<number, string>();
              inline.resolvedByPage = resolvedByPage;
              if (resolvedByPage.get(pageIndex) !== value) {
                resolvedByPage.set(pageIndex, value);
                changed.add(pageIndex);
              }
              continue;
            }
            if (inline.resolved !== value) {
              inline.resolved = value;
              changed.add(pageIndex);
            }
            // Dynamic page numbers keep their measuring placeholder — their
            // value depends on the pagination a rewrite would move.
            if (inline.field == null && inline.text !== value) {
              inline.text = value;
              textChanged = true;
              changed.add(pageIndex);
            }
          }
        }
        continue;
      }
      if (current.kind === "table") {
        for (let rowIndex = current.rows.length - 1; rowIndex >= 0; rowIndex--) {
          const row = current.rows[rowIndex]!;
          for (let cellIndex = row.cells.length - 1; cellIndex >= 0; cellIndex--) {
            const cell = row.cells[cellIndex]!;
            for (let itemIndex = cell.stack.length - 1; itemIndex >= 0; itemIndex--) {
              pending.push(cell.stack[itemIndex]!.block);
            }
          }
        }
        continue;
      }
      if (current.kind === "group") {
        for (let index = current.children.length - 1; index >= 0; index--) {
          pending.push(current.children[index]!.block);
        }
      }
    }
  };

  pages.forEach((page, pageIndex) => {
    const section = sectionOfPage[pageIndex] ?? 0;
    const sectionOptions = sections[section];
    const format = sectionOptions?.pageNumbering?.format;
    const pageRefs = pageStyleRefs[pageIndex]!;
    const slot = furnitureSlot(sectionOptions ?? {}, pageIndex, section);
    const furniture = sectionOptions?.furnitureLaid;
    const furnitureStacks: readonly (readonly LaidOutStackItem[])[] = [
      furniture?.header[slot]?.stack ?? furniture?.header[0]?.stack ?? [],
      furniture?.footer[slot]?.stack ?? furniture?.footer[0]?.stack ?? [],
    ];
    const styleRefs = new Map(pageRefs);
    const followingRefs = followingStyleRefs[pageIndex]!;
    for (const key of new Set([...previousStyleRefs.keys(), ...followingRefs.keys()])) {
      if (styleRefs.has(key)) continue;
      const previous = previousStyleRefs.get(key);
      const following = followingRefs.get(key);
      const text = previous?.last ?? following?.first;
      if (text !== undefined) {
        const firstNumber = previous ? previous.lastNumber : following?.firstNumber;
        const firstFullNumber = previous ? previous.lastFullNumber : following?.firstFullNumber;
        const firstFullNumberWithoutText = previous
          ? previous.lastFullNumberWithoutText
          : following?.firstFullNumberWithoutText;
        styleRefs.set(key, {
          first: text,
          last: text,
          firstNumber,
          lastNumber: firstNumber,
          firstFullNumber,
          lastFullNumber: firstFullNumber,
          firstFullNumberWithoutText,
          lastFullNumberWithoutText: firstFullNumberWithoutText,
        });
      }
    }
    const context: PageFieldContext = {
      pageIndex,
      pageNumber: pageIndex + 1 + (offsets[section] ?? 0),
      pageCount: pages.length,
      section: section + 1,
      sectionPages: sectionPages.get(section) ?? 1,
      ...(format ? { pageFormat: format } : {}),
      styleRefs,
    };
    const seen = new Set<unknown>();
    for (const item of page.items) visit(item.block, pageIndex, context, seen);
    for (const item of page.footnotes?.items ?? []) visit(item.block, pageIndex, context, seen);
    for (const stack of furnitureStacks)
      for (const item of stack) visit(item.block, pageIndex, context, seen, true);
    for (const [key, value] of pageRefs) previousStyleRefs.set(key, value);
  });

  return { changedPages: [...changed].sort((a, b) => a - b), textChanged };
}
