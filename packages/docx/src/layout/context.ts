import type { ProjectedFlowBox } from "@docen/layout";
import type { FormatSchemeOptions } from "@office-open/core/theme";
import type { StylesOptions } from "@office-open/docx";

import type { ThemeColors, ThemeFonts } from "../extensions/utils";
import type { StyleEntry } from "../style-cascade";
import type { NumberingIndex } from "./numbering";

/** Word's "Display for Review" state — how tracked changes project.
 *  "simple"/"none" show the accepted result (marks hidden), "all" shows every
 *  mark, "original" shows the pre-revision text. `authors` limits mark
 *  display to the listed reviewers — other authors' revisions render as
 *  accepted regardless of the view (undefined/empty = every author). */
export interface MarkupDisplay {
  view: "simple" | "all" | "none" | "original";
  authors?: readonly string[];
}

/** Per-document projection context, resolved once and threaded down. */
export interface ProjectContext {
  styles: StylesOptions | undefined;
  /** The current section's page/content box; relative drawing extents resolve
   *  against it while body children project. */
  pageGeometry?: ProjectedFlowBox;
  /** The referenced table style's whole-table `w:pPr`, merged over its
   *  basedOn chain and threaded only while projecting cell content. */
  tableStyleParagraph?: Record<string, unknown>;
  /** id → character style (w:style type="character") — a run's w:rStyle
   *  resolves its run props here (e.g. "Hyperlink" supplies the blue underline
   *  Word paints body links with, while a TOC entry's un-styled hyperlink
   *  stays plain). */
  characterStyles: Map<string, StyleEntry>;
  numberings: NumberingIndex;
  /** Parsed theme font faces for w:*Theme tokens; absent for legacy docs. */
  themeFonts?: ThemeFonts;
  /** Parsed theme colors for w:*theme color references; absent for legacy docs. */
  themeColors?: ThemeColors;
  formatScheme?: FormatSchemeOptions;
  /** Live list counters per numbering reference (level → count), advanced in
   *  document order as numbered paragraphs project. */
  listCounters: Map<string, number[]>;
  /** Comment ranges open at the current document position (w:commentRangeStart
   *  opened, w:commentRangeEnd not yet seen) — ranges span paragraphs, so the
   *  set lives across the projection walk and every text atom inside tints. */
  openComments: Set<number>;
  /** Footnote id → displayed ordinal, assigned in first-reference order
   *  (Word's numbering: the Nth distinct note referenced shows N; the same id
   *  twice shows the same number). Lives across the whole projection walk. */
  footnoteOrdinals: Map<number, number>;
  /** Endnote id → displayed ordinal — same first-reference-order rule as the
   *  footnotes; painted as lowercase Roman (Word's endnote default numFmt). */
  endnoteOrdinals: Map<number, number>;
  /** The document's default tab-grid pitch in px (w:defaultTabStop, twips in
   *  settings.xml resolved once here) — every paragraph's tabs fall back to
   *  it past the last explicit stop. */
  defaultTabStopPx?: number;
  /** The ordinal of the footnote/endnote currently being projected, so its
   *  footnoteRef/endnoteRef mark runs pick up the matching note number. */
  currentNoteOrdinal?: number;
  /** The tracked-changes display state (Word's Display for Review); absent =
   *  every mark projects (the round-trip-faithful default). */
  markup?: MarkupDisplay;
  /** Word's field-code display (Alt+F9): every field projects its instruction
   *  verbatim instead of its cached result — no dynamic page atoms, no
   *  re-hydrated result runs. */
  showFieldCodes?: boolean;
}
