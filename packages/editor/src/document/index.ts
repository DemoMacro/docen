/**
 * `<docen-document>` — a turnkey DOCX editor web component.
 *
 * Wires the Fluent UI host (title-bar + ribbon + document-area) to the canvas
 * route: a viewless Tiptap engine (the single source of truth for content and
 * commands) driving the layout pipeline (compile → project → layout → LeaferJS
 * paint) on every transaction. The title bar drives file I/O (open/save) and
 * language switching, ribbon commands route to the engine, and file I/O goes
 * through `parseDOCX`/`generateDOCX`. The title bar + ribbon re-render on
 * locale change.
 */

import { pinImage } from "@docen/core";
import {
  compileDocument,
  convertMillimetersToTwip,
  defaultParagraphStyleId,
  docxExtensions,
  effectiveRunProps,
  generateDOCX,
  generateMarkdown,
  indexParagraphStyles,
  mergeStyleChain,
  normalizeDocument,
  parseDOCX,
  parseMarkdown,
  prepareDocument,
  resolveFontName,
  type JSONContent,
  type SectionPropertiesOptions,
  type StyleEntry,
  type StylesOptions,
} from "@docen/docx";
import type { Editor } from "@docen/docx/core";
import {
  projectDocument,
  type ProjectedFlowBox,
  type ProjectedPageBackground,
  type ProjectedPageFurniture,
  type ProjectedSection,
} from "@docen/docx/layout";
import {
  browserFontMetrics,
  computePageNumberOffsets,
  EMU_PER_CM,
  EMU_PER_PX,
  layoutFlowSections,
  layoutSectionsIncremental,
  PX_PER_CM,
  TextMeasurer,
  twipToPx,
  type FlowPage,
  type FlowPageInsets,
  type FlowSection,
} from "@docen/layout";
import { attr, customElement } from "@microsoft/fast-element";
import { redoDepth, undoDepth } from "@tiptap/pm/history";
import type { Mark, Node as PMNode } from "@tiptap/pm/model";
import { EditorState, NodeSelection, TextSelection, type Transaction } from "@tiptap/pm/state";

import { descendGroupChild, drawingNodePos, drawingSelectionKind } from "../drawing";
import {
  AddinHost,
  applyTheme,
  mergeRibbonSchema,
  notifyLocaleChange,
  observeLang,
  registerComponents,
  resolveTheme,
  t,
  type DocenAddin,
  type RibbonMenuItem,
  type RibbonTab,
} from "../ui";
import { buildContextualTab, renderRibbonFromSchema } from "../ui/components/ribbon/render";
import { syncCommandSearchAvailability } from "../ui/components/workspace/command-search";
import type { DrawingPropertiesState } from "../ui/components/workspace/drawing-properties-dialog";
import type { FontDialogPatch } from "../ui/components/workspace/font-dialog";
import { proofingLanguageName } from "../ui/components/workspace/language-dialog";
import type { LinkValues } from "../ui/components/workspace/link-dialog";
import type { StyleChoice, ModifyStyleState } from "../ui/components/workspace/modify-style-dialog";
import type {
  NoteKindSettings,
  NoteSettingsValues,
} from "../ui/components/workspace/note-settings-dialog";
import type { WordCountStats } from "../ui/components/workspace/word-count-dialog";
import { createDefaultAddin, textCounter, wordCounter } from "./addin";
import {
  mountEditBridge,
  type EditBridge,
  type StoryKind,
  type StorySlot,
} from "./canvas/edit-bridge";
import { deepEq, dirtyPagesOf } from "./canvas/page-eq";
import {
  CanvasStage,
  type CanvasStageSection,
  type LaidFurnitureSection,
  layFurnitureSections,
} from "./canvas/stage";
// Side-effect: register the document-specific UI components moved out of the
// shared ui/ barrel — <docen-format-pane> (properties fallback),
// <docen-outline> (navigation Headings tab), <docen-styles-pane> (Styles).
import "./components/format-pane";
import "./components/outline";
import "./components/styles-pane";
import { documentStyles, documentTemplate, escapeHtml } from "./chrome";
import { ClipboardCommands } from "./commands/clipboard";
import { CommentsCommands } from "./commands/comments";
import { DesignCommands } from "./commands/design";
import { DialogCommands } from "./commands/dialogs";
import { applyRecipientsRow, MailMergeCommands } from "./commands/mail-merge";
import { NavigationCommands } from "./commands/navigation";
import { ReferencesCommands } from "./commands/references";
import { RevisionsCommands } from "./commands/revisions";
import { SectionCommands } from "./commands/sections";
import { SpellingCommands } from "./commands/spelling";
import type { StylesInspectorData, StylesPaneState } from "./components/styles-pane";
import type { CrossReferenceTarget } from "./cross-reference";
import { pagesToPdf } from "./export-pdf";
import type { ModifyStylePatch, ParagraphDialogPatch } from "./extensions/commands";
// Side-effect import: registers the ribbon/header translation tables.
import "./i18n";
import {
  chartMenuValueOf,
  floatingDrawingAt,
  formatToggleStatesOf,
  inlineDrawingAt,
  inlineImageAt,
  positionMenuValueOf,
  tableAncestry,
  textDirectionMenuValueOf,
  wrapMenuValueOf,
  WIRED_DISPATCH,
} from "./extensions/commands";
import { collectRevisions } from "./extensions/track-changes";
import { liveFieldResolver, resolvePageFieldsBounded, styleRefAliasesOf } from "./field-resolve";
import { customPropertiesOf, finiteNumber, type FieldContext, type FieldFrame } from "./fields";
import { LOCAL_HANDLED, READONLY_LIVE, SAVE_FORMATS, detectOpenFormat } from "./file-formats";
import { insertMathSymbol } from "./math";
import { pageNumberInlinePreset, pageNumberStoryPreset } from "./page-number";
import { mergeSectionProperties } from "./page-setup";
import { compressPictureSrc, pickTransparentColor, type CropRect } from "./pixels";
import {
  DEFAULT_RIBBON_TAB,
  chartDesignTab,
  equationContextTab,
  formatMeasureTwip,
  headerFooterContextTab,
  pictureFormatTab,
  ribbonActions,
  ribbonTabs,
  styleGalleryItems,
  shapeFormatTab,
  tableContextTabs,
  useCmUnits,
} from "./ribbon";
import { spellSuggestions } from "./spelling";
import {
  pageNumberStoryKind,
  storyAnchorPageAfterLayout,
  storyStatusLocation,
} from "./story-state";

/** Split buttons whose face carries no command of its own — the handler only
 *  exists for the drop-down variants' values (Word's menu buttons; a face
 *  click opens the menu instead of emitting a valueless command). */
const FACE_ONLY_SPLITS: ReadonlySet<string> = new Set(["autofit", "columns"]);

/** Quick Access Toolbar candidates (Word's customize-QAT menu): each id is a
 *  routed command (`event`), shown in the title bar while checked. The shown
 *  set persists in localStorage (`docen:qat`); the order here is the bar's. */
const QAT_CANDIDATES: readonly { id: string; icon: string; labelKey: string }[] = [
  { id: "new", icon: "new", labelKey: "header.new" },
  { id: "open", icon: "open", labelKey: "header.open" },
  { id: "save", icon: "save", labelKey: "header.save" },
  { id: "print", icon: "print", labelKey: "header.print" },
  { id: "undo", icon: "undo", labelKey: "header.undo" },
  { id: "redo", icon: "redo", labelKey: "header.redo" },
  { id: "repeat", icon: "repeat", labelKey: "header.repeat" },
  { id: "spell-check", icon: "spell-check", labelKey: "ribbon.cmd.spell-check" },
];
const QAT_DEFAULT: readonly string[] = ["save", "undo", "redo"];
const QAT_STORAGE_KEY = "docen:qat";
const AUTOSAVE_ON_KEY = "docen:autosave";
/** localStorage quota is ~5MB per origin — skip the write (keep the last
 *  backup) rather than throwing mid-typing. */
const AUTOSAVE_MAX_CHARS = 4_000_000;
/** Layout budget per incremental render slice (ms) — the open path lays
 *  sealed pages for this long, then yields a frame to the browser. */
const LAYOUT_SLICE_MS = 12;
/** Pagination-feedback budget: resolve passes per render. A pass rewrites the
 *  measured text of non-numbering fields (SECTION/SECTIONPAGES) and re-lays;
 *  the cap makes a field-value/pagination oscillation terminate (the last
 *  resolution wins; page numbers themselves never feed back — their atoms
 *  keep the measuring placeholder). See {@link resolvePageFieldsBounded}. */
const FIELD_RESOLVE_PASSES = 3;
/** Double-click window (ms) — the format painter's sticky toggle and the
 *  bare-click stroke deferral both track the system double-click time. */
const PAINTER_DOUBLE_CLICK_MS = 500;

/** Scalar paragraph properties the Paragraph dialog consumes — the slots the
 *  prefill cascade picks up from the style chain and docDefaults when the
 *  paragraph's own attrs leave them unset. Mirrors the dialog's patch keys. */
const PARAGRAPH_FLAG_KEYS = [
  "alignment",
  "outlineLevel",
  "mirrorIndents",
  "adjustRightInd",
  "snapToGrid",
  "contextualSpacing",
  "widowControl",
  "keepNext",
  "keepLines",
  "pageBreakBefore",
  "suppressLineNumbers",
  "suppressAutoHyphens",
  "kinsoku",
  "wordWrap",
  "overflowPunct",
  "autoSpaceDE",
  "autoSpaceDN",
  "textAlignment",
] as const;

/** The projection half's output — the flow inputs both the synchronous drain
 *  and the incremental walk lay. */
interface ProjectedFlowInputs {
  sections: (ProjectedSection & CanvasStageSection)[];
  background?: ProjectedPageBackground;
  flowSections: FlowSection[];
  viewMode: "print" | "web" | "draft" | "read";
  continuous: boolean;
}

/** Run marks the Style Inspector lists as direct formatting (i18n keys — the
 *  ribbon's command labels double as the formatting names). */
const MARK_LABELS: Readonly<Record<string, string>> = {
  bold: "ribbon.cmd.bold",
  italic: "ribbon.cmd.italic",
  underline: "ribbon.cmd.underline",
  strike: "ribbon.cmd.strike",
  subscript: "ribbon.cmd.subscript",
  superscript: "ribbon.cmd.superscript",
};

/** The built-in paragraph styles whose display name Word localizes ("Heading 1"
 *  / "标题 1") regardless of what the document's styles.xml calls them. Keys
 *  are lower-cased style ids. */
const BUILT_IN_STYLE_KEYS: Readonly<Record<string, string>> = {
  normal: "styleName.normal",
  heading1: "styleName.heading1",
  heading2: "styleName.heading2",
  heading3: "styleName.heading3",
  heading4: "styleName.heading4",
  heading5: "styleName.heading5",
  heading6: "styleName.heading6",
  heading7: "styleName.heading7",
  heading8: "styleName.heading8",
  heading9: "styleName.heading9",
  title: "styleName.title",
  subtitle: "styleName.subtitle",
  quote: "styleName.quote",
  intensequote: "styleName.intenseQuote",
  listparagraph: "styleName.listParagraph",
};

/** The OOXML w:name each built-in style ships with — a style whose explicit
 *  name differs (case-insensitively) was renamed and shows that name as-is;
 *  the untouched defaults keep localizing. */
const BUILT_IN_DEFAULT_NAMES: Readonly<Record<string, string>> = {
  normal: "Normal",
  heading1: "heading 1",
  heading2: "heading 2",
  heading3: "heading 3",
  heading4: "heading 4",
  heading5: "heading 5",
  heading6: "heading 6",
  heading7: "heading 7",
  heading8: "heading 8",
  heading9: "heading 9",
  title: "Title",
  subtitle: "Subtitle",
  quote: "Quote",
  intensequote: "Intense Quote",
  listparagraph: "List Paragraph",
};

/** Patch a section's header/footer slot inside the doc JSON tree — the
 *  section owns its slots on the paragraph closing it (the Nth
 *  sectionProperties paragraph in document order, the same address
 *  #readStorySource reads and #persistStory writes). Returns undefined when
 *  that paragraph doesn't exist (the final section closes at the body end —
 *  its slots live on the doc attrs). Copies along the walked path only; the
 *  editor state's objects are shared and must not mutate. */
function patchSectionSlots(
  root: JSONContent,
  sectionIndex: number,
  key: "sectionHeaders" | "sectionFooters",
  slot: StorySlot,
  content: JSONContent[],
): JSONContent | undefined {
  let remaining = sectionIndex;
  const walk = (node: JSONContent): JSONContent | undefined => {
    if (node.type === "paragraph") {
      const attrs = (node.attrs ?? {}) as Record<string, unknown>;
      if (attrs.sectionProperties != null) {
        if (remaining === 0) {
          const group = (attrs[key] ?? {}) as Record<string, unknown>;
          return {
            ...node,
            attrs: { ...attrs, [key]: { ...group, [slot]: content } },
          };
        }
        remaining--;
      }
    }
    if (!Array.isArray(node.content)) return undefined;
    for (let i = 0; i < node.content.length; i++) {
      const patched = walk(node.content[i]!);
      if (patched) {
        const children = node.content.slice();
        children[i] = patched;
        return { ...node, content: children };
      }
    }
    return undefined;
  };
  return walk(root);
}

/** The style's run definition as the Font dialog's prefill (the Format >
 *  Font open — absent values leave the combo blank, inherit-again). */
function fontPatchOfRun(run: Record<string, unknown>): FontDialogPatch {
  const underline = run.underline as { type?: unknown; color?: unknown } | undefined;
  return {
    font: typeof run.font === "string" ? run.font : null,
    size: typeof run.size === "number" ? String(run.size) : null,
    bold: run.bold === true,
    italic: run.italic === true,
    underlineStyle: typeof underline?.type === "string" ? underline.type : null,
    underlineColor: typeof underline?.color === "string" ? underline.color : null,
    strike: run.strike === true,
    doubleStrike: run.doubleStrike === true,
    superscript: run.vertAlign === "superscript",
    subscript: run.vertAlign === "subscript",
    smallCaps: run.smallCaps === true,
    allCaps: run.caps === true,
    hidden: run.vanish === true,
  };
}

/** The Font dialog's commit as a style-definition run block — the Format >
 *  Font write maps dialog fields onto the w:rPr children (unchecked = the
 *  field drops out, the style inherits again). */
function fontRunPropsOf(patch: FontDialogPatch): Record<string, unknown> {
  const size = patch.size ? Number(patch.size) : undefined;
  return {
    font: patch.font ?? undefined,
    size,
    sizeComplexScript: size,
    bold: patch.bold || undefined,
    italic: patch.italic || undefined,
    underline: patch.underlineStyle
      ? {
          type: patch.underlineStyle,
          ...(patch.underlineColor ? { color: patch.underlineColor } : {}),
        }
      : undefined,
    strike: patch.strike || undefined,
    doubleStrike: patch.doubleStrike || undefined,
    smallCaps: patch.smallCaps || undefined,
    caps: patch.allCaps || undefined,
    vertAlign: patch.superscript ? "superscript" : patch.subscript ? "subscript" : undefined,
    vanish: patch.hidden || undefined,
  };
}

/** The inlinePassthrough carrying a math payload at the selection — the
 *  equation context tab's trigger. A caret hugging the atom (before or after)
 *  or a NodeSelection wrapping it counts; `pos` is the atom's document
 *  position so the host can re-select it after inserts shift positions. */
function mathAtomAt(state: EditorState): { node: PMNode; pos: number } | null {
  const { $from } = state.selection;
  const before = $from.parent.childAfter($from.parentOffset);
  const after = $from.parent.childBefore($from.parentOffset);
  for (const child of [before, after]) {
    const node = child.node;
    if (!node || node.type.name !== "inlinePassthrough") continue;
    try {
      const data = JSON.parse(String(node.attrs.data ?? "{}")) as { math?: unknown };
      if (data.math) return { node, pos: $from.start() + child.offset };
    } catch {
      /* opaque payload — not a math atom */
    }
  }
  return null;
}

/**
 * Task pane identifiers, mirroring the Office `<TaskpaneId>` concept. The host
 * ships two built-in panes: `navigation` (start/left) and `properties` (end/right).
 */
export type TaskPaneId =
  | "navigation"
  | "properties"
  | "comments"
  | "clipboard"
  | "proofing"
  | "revisions"
  | "styles";

/**
 * Visibility mode values, matching `Office.VisibilityMode` (`taskpane` | `hidden`).
 * Carried on {@link docen:taskpane-visibility-change} event details.
 */
export type VisibilityMode = "taskpane" | "hidden";

/** Arrange events that serve floating drawings only — with anything else
 *  selected (or just a caret) their commands decline. */
const FLOATING_ONLY = new Set([
  "align-objects",
  "bring-forward",
  "send-backward",
  "bring-to-front",
  "send-to-back",
]);

/** Arrange events that also serve an inline drawing — wrap and position
 *  convert it to a floating one (Word's galleries convert on click). */
const FLOATING_OR_INLINE = new Set(["wrap", "position"]);

/** Rotate also serves an inline picture; inline shapes and charts don't
 *  rotate. */
const FLOATING_OR_INLINE_IMAGE = new Set(["rotate"]);

@customElement({ name: "docen-document", template: documentTemplate, styles: documentStyles })
class DocenDocument extends AddinHost<Editor> {
  // ── Reactive attributes (@attr) — no `reflect` (attribute → property stays
  //  one-way). addinsAttr (attribute "addins") dodges AddinHost.addinsChanged
  //  and the `addins` getter.
  @attr editable?: string;
  @attr filename?: string;
  @attr user?: string;
  @attr avatar?: string;
  @attr({ attribute: "section-properties" }) sectionProperties?: string;
  @attr styles?: string;
  @attr({ attribute: "addins" }) addinsAttr?: string;
  @attr theme?: string;
  /** Leafer engine debug overlay — "bounds" | "hit" | "repaint" | "on". */
  @attr debug?: string;
  /** The document view (Word's View tab): "print" | "web" | "draft" | "read".
   *  Anything else falls back to "print". */
  @attr view?: string;

  #bridge?: EditBridge;
  /** The Markdown input mode (Options → Markdown) — session-level, like the
   *  spelling toggle: the bridge reads it per keystroke via a getter. */
  #markdown = true;
  /** Whether the document's settings.xml carries a read-only editing
   *  restriction (Options → Document). Folds into every editable
   *  computation — never a second setEditable writer. */
  #docProtected = false;
  /** References-tab commands (citations/bibliography/index marking), split
   *  out of this class — see commands/references.ts. */
  readonly #spelling = new SpellingCommands({
    // Word checks the story being edited, not the body — route through the
    // bridge's active story so run/replace/right-click follow it.
    editor: () => this.#bridge?.activeEditor() ?? this.editor,
    bridge: () => this.#bridge,
    element: () => this,
  });
  readonly #navigation = new NavigationCommands({
    editor: () => this.editor,
    bridge: () => this.#bridge,
    element: () => this,
    setTextSelection: (from, to) => this.#setTextSelection(from, to),
  });
  readonly #design = new DesignCommands({
    editor: () => this.editor,
    bridge: () => this.#bridge,
    element: () => this,
  });
  readonly #comments = new CommentsCommands({
    editor: () => this.editor,
    bridge: () => this.#bridge,
    element: () => this,
    showTaskpane: (id) => this.showTaskpane(id),
  });
  readonly #revisions = new RevisionsCommands({
    editor: () => this.editor,
    bridge: () => this.#bridge,
    element: () => this,
  });
  readonly #references = new ReferencesCommands({
    editor: () => this.editor,
    bridge: () => this.#bridge,
    element: () => this,
  });
  /** Mailings-tab merge commands (recipients/merge fields/preview), split out
   *  of this class — see commands/mail-merge.ts. */
  readonly #merge = new MailMergeCommands({
    editor: () => this.editor,
    bridge: () => this.#bridge,
    element: () => this,
    rerender: () => this.#renderDoc(this.getJSON()),
  });
  /** Dialog-commit commands (paragraph/font/table/Chinese layout/caption/
   *  cross-reference), split out of this class — see commands/dialogs.ts. */
  readonly #dialogs = new DialogCommands({
    editor: () => this.editor,
    bridge: () => this.#bridge,
    element: () => this,
    syncStatusLanguage: () => this.#syncStatusLanguage(),
    filename: () => this.filename,
    fieldFrame: (pos) => this.#fieldFrame(pos),
    positionTerms: () => ({
      above: t("crossRef.above", this),
      below: t("crossRef.below", this),
    }),
  });
  /** "This section" commands (sectPr read/write, page setup presets, the
   *  page-setup/columns/borders dialogs), split out of this class — see
   *  commands/sections.ts. */
  readonly #sections = new SectionCommands({
    editor: () => this.editor,
    bridge: () => this.#bridge,
    element: () => this,
    flow: () => this.#flow,
  });
  /** Paste lanes, the paste-options bar, and the Office Clipboard pane,
   *  split out of this class — see commands/clipboard.ts. */
  readonly #clipboard = new ClipboardCommands({
    editor: () => this.editor,
    bridge: () => this.#bridge,
    element: () => this,
  });
  #stage?: CanvasStage;
  #stageHost?: HTMLElement;
  #measurer = new TextMeasurer(browserFontMetrics);
  #pages: readonly FlowPage[] = [];
  /** Page index → section index (the caret's section and per-page geometry
   *  read through it). */
  #sectionOfPage: readonly number[] = [];
  /** The first section's flow box (page-width presets / TOC tab position;
   *  a multi-section refinement reads the caret's own section). */
  #flow?: ProjectedFlowBox;
  #fileInput?: HTMLInputElement;
  #imageInput?: HTMLInputElement;
  #pictureInput?: HTMLInputElement;
  /** Cached doc nodeSize + Office-style word count so caret-move transactions
   *  don't re-walk the whole document (recomputed only when content changes). */
  #lastDocSize = -1;
  #lastWords = 0;
  #unobserveLang?: () => void;
  /** Watches the host's `lang` attribute and forwards it to the internal
   *  <docen-workspace> + notifies locale observers. MutationObserver because
   *  @attr `lang` clashes with HTMLElement.lang (TS2416); manual
   *  observedAttributes would break FASTElement's @attr dispatch. */
  #langObserver?: MutationObserver;
  /** Tears down the transaction listener mirroring caret font/size → comboboxes. */
  #fontSyncCleanup?: () => void;
  // Format Painter captured formatting + the listeners that apply it. Marks
  // and paragraph attrs capture together; sticky mode (double click) paints
  // every following selection until Esc or another painter click.
  #painterMarks: readonly Mark[] | null = null;
  #painterPara: Record<string, unknown> | null = null;
  #painterOff?: () => void;
  #painterKeyOff?: () => void;
  #painterSticky = false;
  #painterClickAt = 0;
  #painterStrokeTimer?: ReturnType<typeof setTimeout>;
  /** Current zoom level (percent) applied by the page stage's slot sizing. */
  #zoom = 100;
  /** Cached unwrapped JSON (host.getJSON result). Invalidated on every user/doc
   *  change; recomputed lazily. Saves the editor.getJSON walk on every
   *  save/autosave/getJSON call. */
  #cachedJSON?: JSONContent;
  #jsonDirty = true;
  /** The header/footer story under edit (null = none). `#storyPage` is the
   *  anchor page the story edits in place on. */
  #storyKind: StoryKind | null = null;
  #storyPage = -1;
  /** Stable section identity for the active header/footer story. */
  #storySection = -1;
  /** Word's Display for Review state (Review → Tracking): how tracked changes
   *  project onto the canvas, optionally scoped to one reviewer's revisions.
   *  Pure display state — the marks in the document are untouched. */
  #markupView: "simple" | "all" | "none" | "original" = "simple";
  #markupAuthors: string[] | null = null;
  /** Word's field-code display (Alt+F9): projects every field as its
   *  instruction text instead of the cached result. Pure display state — the
   *  document's field atoms are untouched. */
  #fieldCodes = false;
  /** A loaded document asked for w:updateFields (Options → Update fields on
   *  open): consumed by the first completed render, when the bridge's page
   *  map is fresh, to run one Update All Fields. */
  #updateFieldsOnOpen = false;
  /** Table Design → Draw Border: the pen in tcBorders form (style token,
   *  size in eighth-points, color) plus the armed paint/erase mode. While
   *  armed the canvas presses sweep table edges instead of selecting. */
  #pen: { style: string; size: number; color: string } = {
    style: "single",
    size: 4,
    color: "auto",
  };
  #borderPainting = false;
  #borderErase = false;
  #borderPaintKeyOff?: () => void;

  /** Insert → Shapes: the armed preset token (null = disarmed). While armed
   *  the canvas presses drag a ghost rectangle and insert the preset at it
   *  (Word's drag-to-draw); Esc disarms, draws keep it armed. */
  #armedShape: string | null = null;
  #armedShapeKeyOff?: () => void;

  /** The underlying Tiptap Editor (undefined before connect / after disconnect).
   *  Exposed so a host (the @docen/vue adapter, or any parent element) can drive
   *  commands programmatically — setContent / getJSON / chain / ... — without
   *  routing through the ribbon. */
  get editor(): Editor | undefined {
    return this.#bridge?.editor;
  }

  #activeEditor(): Editor | undefined {
    return this.#bridge?.activeEditor() ?? this.editor;
  }

  /** DocenHost surface — bridge the editor-agnostic `unknown` content contract
   *  to the typed {@link getJSON} / {@link setJSON} API. Addins (and any
   *  DocenHost consumer) read/write content through here without knowing the
   *  runtime is Tiptap JSON. */
  getContent(): unknown {
    return this.getJSON();
  }

  setContent(content: unknown): void {
    if (content && typeof content === "object") {
      this.setJSON(content as JSONContent);
      return;
    }
    console.warn("[docen-document] content is not a JSON object — ignored");
  }

  // ── @attr change callbacks — every handler is guarded (bridge/shadowRoot
  //  check) so an early fire during FAST's attribute hydration is a no-op.
  editableChanged(): void {
    this.#syncEditable();
    this.#syncEditModeMenu();
  }

  filenameChanged(): void {
    this.#renderChrome();
  }

  userChanged(): void {
    this.#renderChrome();
  }

  avatarChanged(): void {
    this.#renderChrome();
  }

  sectionPropertiesChanged(): void {
    this.#applySectionPropertiesAttr();
  }

  stylesChanged(): void {
    this.#applyStylesAttr();
  }

  viewChanged(): void {
    this.#applyView();
  }

  addinsAttrChanged(): void {
    this.#applyAddinsAttr();
  }

  themeChanged(): void {
    this.#applyThemeAttr(this.theme ?? "");
  }

  debugChanged(): void {
    this.#stage?.setDebug(this.debug);
  }

  /** Esc fallback: restore the ribbon to "always shown" after the browser leaves fullscreen. */
  /** ribbon-mode-change → drive browser fullscreen + status-bar hide.
   *  auto-hide = Full Screen (Office); any other mode exits it. Named so it can
   *  be removed on disconnect (an anonymous listener would leak on reconnect). */
  readonly #onRibbonModeChange = (event: Event): void => {
    const workspace = this.shadowRoot?.querySelector("docen-workspace");
    if (!workspace) return;
    const mode = (event as CustomEvent<{ mode: string }>).detail.mode;
    if (mode === "auto-hide") {
      void this.requestFullscreen?.().catch(() => {});
      workspace.setAttribute("data-fullscreen", "");
    } else {
      if (document.fullscreenElement) void document.exitFullscreen?.().catch(() => {});
      workspace.removeAttribute("data-fullscreen");
    }
  };

  readonly #onFullscreenChange = (): void => {
    if (document.fullscreenElement) return;
    const ribbon = this.shadowRoot?.querySelector("docen-ribbon");
    if (ribbon) ribbon.setAttribute("mode", "always-shown");
  };

  /** Status-bar zoom slider → apply the new zoom level. Named (not inline) so it
   *  can be removed on disconnect. */
  readonly #onZoomChange = (event: CustomEvent<{ zoom: number }>): void => {
    this.#setZoom(event.detail.zoom);
  };

  /** Ctrl+wheel zoom over the page area (Word/Office behavior). Captured ahead
   *  of the stage shell's wheel handling, which stops propagation for its own
   *  scroll — plain wheel keeps scrolling; only the Ctrl chord zooms. */
  readonly #onWheel = (event: WheelEvent): void => {
    if (!event.ctrlKey && !event.metaKey) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    this.#setZoom(this.#zoom + (event.deltaY < 0 ? 10 : -10));
  };

  /** Ctrl+= / Ctrl+- / Ctrl+0 zoom, Ctrl+F find (Word behavior). Zoom is
   *  ignored inside ribbon comboboxes and other inputs (so the keystroke reaches
   *  them); Ctrl+F is global. preventDefault blocks the browser's native zoom/find. */
  readonly #onZoomKey = (event: KeyboardEvent): void => {
    // Alt+Q focuses the command search (Office's "Tell me what you want to
    // do" shortcut). Handled before the Ctrl/Meta gate below.
    if (
      event.altKey &&
      !event.ctrlKey &&
      !event.metaKey &&
      (event.key === "q" || event.key === "Q")
    ) {
      event.preventDefault();
      const search = this.shadowRoot?.querySelector("docen-command-search") as HTMLElement | null;
      search?.focus();
      return;
    }
    // Ctrl+Shift+S focuses the Styles gallery (Word's Apply Styles shortcut).
    if (
      (event.ctrlKey || event.metaKey) &&
      event.shiftKey &&
      (event.key === "s" || event.key === "S")
    ) {
      event.preventDefault();
      (
        this.shadowRoot?.querySelector('docen-ribbon-gallery[event="style"]') as HTMLElement | null
      )?.focus();
      return;
    }
    // F12 = Save As (Word).
    if (event.key === "F12") {
      event.preventDefault();
      void this.#saveAs();
      return;
    }
    // F7 = Spelling & Grammar (Word).
    if (event.key === "F7") {
      event.preventDefault();
      this.#onCommand(new CustomEvent("command", { detail: { event: "spell-check" } }));
      return;
    }
    // Alt+= inserts a blank inline equation (Word's Insert Equation shortcut).
    if (event.altKey && !event.ctrlKey && !event.metaKey && event.key === "=") {
      event.preventDefault();
      this.#insertEquation("plain");
      return;
    }
    // F9 updates the field at the caret; Alt+F9 toggles field-code display
    // (Word's Update Field / View Field Codes).
    if (event.key === "F9") {
      event.preventDefault();
      if (event.altKey) this.toggleFieldCodes();
      else this.#dialogs.fieldUpdateAtSelection();
      return;
    }
    if (!(event.ctrlKey || event.metaKey)) return;
    // Ctrl+Shift+8 toggles formatting marks (Word). Shift+8 turns the key
    // into "*" on US layouts, so both spellings count.
    if (event.shiftKey && (event.key === "8" || event.key === "*")) {
      event.preventDefault();
      this.setShowMarks(!this.getShowMarks());
      return;
    }
    // Ctrl+F opens Find, Ctrl+H opens Find & Replace (Word behavior).
    if (event.key === "f" || event.key === "F") {
      event.preventDefault();
      this.#navigation.openSearch();
      return;
    }
    if (event.key === "h" || event.key === "H") {
      event.preventDefault();
      this.#navigation.openFindReplace();
      return;
    }
    // Ctrl+S saves (Word) — before the input gate, a save applies everywhere.
    if (event.key === "s" || event.key === "S") {
      event.preventDefault();
      if (!this.#emitCancelable("docen:save")) void this.#saveAs();
      return;
    }
    // Ctrl+P prints the canvas pages (Word) — not the browser's DOM print.
    if (event.key === "p" || event.key === "P") {
      event.preventDefault();
      if (!this.#emitCancelable("docen:print")) void this.#print();
      return;
    }
    // composedPath()[0] is the real target inside the shadow DOM (e.g. a combobox input).
    const target = event.composedPath()[0] as HTMLElement | null;
    if (
      target instanceof HTMLElement &&
      target.closest("input, textarea, docen-ribbon-combobox") &&
      // The bridge textarea IS the document input — zoom must stay live with
      // the caret in the document.
      !target.closest("[data-docen-bridge-input]")
    )
      return;
    // Ctrl+K opens the Link dialog (Word) — after the input gate, so a
    // combobox keystroke is never hijacked.
    if (
      (event.key === "k" || event.key === "K") &&
      !(target instanceof HTMLElement && target.closest("[data-docen-bridge-input]"))
    ) {
      event.preventDefault();
      this.#insertLink();
      return;
    }
    const key = event.key;
    if (key === "+" || key === "=") {
      event.preventDefault();
      this.#setZoom(this.#zoom + 10);
    } else if (key === "-" || key === "_") {
      event.preventDefault();
      this.#setZoom(this.#zoom - 10);
    } else if (key === "0") {
      event.preventDefault();
      this.#setZoom(100);
    }
  };

  /** Set a text selection (or a range) on the viewless editor. Same runtime
   *  PM instance — the cast bridges the dual d.ts identity between this
   *  package's @tiptap/pm and the engine's. */
  #setTextSelection(from: number, to?: number): void {
    const editor = this.editor;
    if (!editor) return;
    const sel = TextSelection.create(editor.state.doc, from, to);
    editor.view.dispatch(editor.state.tr.setSelection(sel as never));
    this.#bridge?.focus();
  }

  /** Editing → Select menu. "all" uses the official selectAll() command;
   *  "objects"/"similar" are placeholders. */
  #select(value?: string): void {
    // The story the caret lives in — Ctrl+A selects the story text, the menu
    // command must agree with it (a stale main-doc range would be invisible).
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!editor) return;
    if ((value ?? "all") !== "all") return;
    this.#bridge?.focus();
    editor.commands.selectAll();
  }

  /** Editing → Find drop-down → Go To: prompt for a page number and move the
   *  caret to that page, scrolling it into view. */
  #goToPage(): void {
    const bridge = this.#bridge;
    if (!bridge) return;
    const input = window.prompt(t("ribbon.opt.go-to-prompt", this));
    if (input == null) return;
    const page = parseInt(input, 10);
    if (!Number.isFinite(page) || page < 1 || page > this.#pages.length) return;
    const pos = bridge.firstPosOfPage(page - 1);
    if (pos == null) return;
    this.#setTextSelection(pos);
    bridge.scrollIntoView(pos);
  }

  /** Format Painter: a click captures the marks + paragraph formatting at the
   *  caret/selection and arms a one-shot pointerup; the next selection (or a
   *  tapped paragraph — Word paints the whole paragraph under a bare click)
   *  receives both and disarms. A double click arms sticky mode — every
   *  following selection paints until Esc or another painter click (Word's
   *  format painter). A click while armed cancels. */
  #toggleFormatPainter(): void {
    const now = performance.now();
    const rapid = now - this.#painterClickAt < PAINTER_DOUBLE_CLICK_MS;
    this.#painterClickAt = now;
    if (this.#painterMarks) {
      if (rapid) {
        // Second click of a double click: stay armed, paint repeatedly.
        this.#painterSticky = true;
        return;
      }
      this.#stopFormatPainter();
      return;
    }
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!editor) return;
    // One canvas tool at a time — arming this brush puts the others down.
    this.#stopShapeDrawing();
    this.#stopBorderPainting();
    // Probe one character in: $from sits on the boundary, and
    // ResolvedPos.marks() reads the character BEFORE the position — the first
    // selected (or caret-following) character's marks (e.g. bold stamped on
    // [from,to)) would be lost. Word captures at the bare caret too.
    this.#painterMarks = editor.state.doc.resolve(editor.state.selection.from + 1).marks();
    const $from = editor.state.selection.$from;
    if ($from.parent.type.name === "paragraph") {
      // Paragraph formatting paints too (Word: alignment, indent, spacing,
      // lists). The section-close markers belong to the target's position,
      // not the source's — stripped here, preserved on apply.
      const para = { ...($from.parent.attrs as Record<string, unknown>) };
      delete para.sectionProperties;
      delete para.sectionHeaders;
      delete para.sectionFooters;
      this.#painterPara = para;
    }
    this.#painterSticky = rapid;
    this.toggleAttribute("format-painter", true);
    // Arming runs outside any transaction (the lit state rides the attribute,
    // and #syncFormatButtons only fires per transaction).
    this.#syncFormatButtons();
    // Word paints on a document press, not a chrome press: a pointerup over
    // the ribbon, title bar, or panes — this painter's own button included —
    // leaves the stroke armed, so the button's click stays the sole toggle
    // (its pointerup would otherwise consume the stroke before the click can
    // toggle, and a second, unhurried click could never cancel).
    const paintStroke = (ed: Editor): void => {
      this.#applyFormatPainter(ed);
      // Sticky stays armed for the next selection/paragraph click.
      if (!this.#painterSticky) this.#stopFormatPainter();
    };
    const onUp = (event: PointerEvent): void => {
      if (!event.composedPath().some((n) => (n as HTMLElement).localName === "docen-document-area"))
        return;
      const ed = this.#bridge?.activeEditor() ?? this.editor;
      if (!ed) return;
      // A stroke over a selection paints it at once. A bare click defers
      // past the double-click window: the first press of a word-select
      // double click still reads the bare caret, and painting that whole
      // paragraph would bury the word the second press selects. Any new
      // press (the double click's own) drops the pending stroke; a quiet
      // window applies Word's whole-paragraph paint.
      clearTimeout(this.#painterStrokeTimer);
      if (!ed.state.selection.empty) {
        paintStroke(ed);
        return;
      }
      this.#painterStrokeTimer = setTimeout(() => {
        this.#painterStrokeTimer = undefined;
        if (!this.#painterMarks && !this.#painterPara) return;
        const cur = this.#bridge?.activeEditor() ?? this.editor;
        if (cur) paintStroke(cur);
      }, PAINTER_DOUBLE_CLICK_MS);
    };
    const onDown = (): void => {
      clearTimeout(this.#painterStrokeTimer);
      this.#painterStrokeTimer = undefined;
    };
    const onKey = (event: Event): void => {
      if ((event as KeyboardEvent).key === "Escape") this.#stopFormatPainter();
    };
    this.addEventListener("pointerdown", onDown);
    this.addEventListener("pointerup", onUp);
    this.addEventListener("keydown", onKey);
    this.#painterOff = () => {
      this.removeEventListener("pointerdown", onDown);
      this.removeEventListener("pointerup", onUp);
    };
    this.#painterKeyOff = () => this.removeEventListener("keydown", onKey);
  }

  /** Stamp the captured marks + paragraph attrs onto the current selection —
   *  a bare click (no drag) paints the whole paragraph under the caret. */
  #applyFormatPainter(ed: Editor): void {
    const { from, to, empty } = ed.state.selection;
    if (!this.#painterMarks && !this.#painterPara) return;
    let markFrom = from;
    let markTo = to;
    if (empty) {
      const $pos = ed.state.doc.resolve(from);
      if ($pos.parent.type.name !== "paragraph") return;
      markFrom = $pos.start();
      markTo = $pos.end();
    }
    const tr = ed.state.tr;
    for (const mark of this.#painterMarks ?? []) tr.addMark(markFrom, markTo, mark);
    if (this.#painterPara) {
      ed.state.doc.nodesBetween(markFrom, markTo, (node, pos) => {
        if (node.type.name !== "paragraph") return;
        const next: Record<string, unknown> = { ...this.#painterPara! };
        // The target keeps its own section-close markers.
        const target = node.attrs as Record<string, unknown>;
        for (const key of ["sectionProperties", "sectionHeaders", "sectionFooters"]) {
          if (target[key] != null) next[key] = target[key];
        }
        tr.setNodeMarkup(pos, undefined, next);
      });
    }
    ed.view.dispatch(tr);
  }

  #stopFormatPainter(): void {
    clearTimeout(this.#painterStrokeTimer);
    this.#painterStrokeTimer = undefined;
    this.#painterMarks = null;
    this.#painterPara = null;
    this.#painterSticky = false;
    this.removeAttribute("format-painter");
    // The disarm may land outside a transaction (Esc, a bare click) — the
    // apply path's transaction fires the sync itself, this covers the rest.
    this.#syncFormatButtons();
    this.#painterOff?.();
    this.#painterOff = undefined;
    this.#painterKeyOff?.();
    this.#painterKeyOff = undefined;
  }

  /** Arm the border painter (Table Design → Draw Border): canvas presses
   *  sweep table edges until Esc or a re-click disarms (the keydown follows
   *  the format painter's arm-while-armed lifecycle). */
  #armBorderPainter(erase: boolean): void {
    // One canvas tool at a time — arming this brush puts the others down.
    this.#stopShapeDrawing();
    this.#stopFormatPainter();
    this.#borderPainting = true;
    this.#borderErase = erase;
    const onKey = (event: Event): void => {
      if ((event as KeyboardEvent).key === "Escape") this.#stopBorderPainting();
    };
    this.addEventListener("keydown", onKey);
    this.#borderPaintKeyOff = () => this.removeEventListener("keydown", onKey);
  }

  #stopBorderPainting(): void {
    this.#borderPainting = false;
    this.#borderErase = false;
    this.#borderPaintKeyOff?.();
    this.#borderPaintKeyOff = undefined;
  }

  /** Arm the Shapes drawer (Insert → Shapes pick): the next canvas press
   *  draws and disarms. The keydown captures — before a draw an Escape only
   *  means "put the pencil down", not the bridge's selection Escapes
   *  underneath. */
  #armShapeDrawer(preset: string): void {
    // One canvas tool at a time — arming the drawer puts the brushes down.
    this.#stopFormatPainter();
    this.#stopBorderPainting();
    this.#armedShape = preset;
    const onKey = (event: Event): void => {
      if ((event as KeyboardEvent).key === "Escape") {
        event.stopPropagation();
        this.#stopShapeDrawing();
      }
    };
    this.addEventListener("keydown", onKey, true);
    this.#armedShapeKeyOff = () => this.removeEventListener("keydown", onKey, true);
  }

  #stopShapeDrawing(): void {
    this.#armedShape = null;
    this.#armedShapeKeyOff?.();
    this.#armedShapeKeyOff = undefined;
  }

  /** Mirror the font name / size and paragraph style at the caret into the
   *  ribbon comboboxes — Word behavior: the boxes report the formatting at the
   *  cursor, not a fixed default. Re-runs on every editor transaction (caret
   *  moves, marks change). */
  #setupFontSync(): void {
    const editor = this.editor;
    if (!editor) return;
    const sync = (): void => this.#syncEditorChrome();
    editor.on("transaction", sync);
    sync();
    this.#fontSyncCleanup = (): void => {
      editor.off("transaction", sync);
    };
  }

  #syncEditorChrome(): void {
    this.#syncFontControls();
    this.#syncStyleControl();
    this.#syncStoryMenus();
    this.#syncContextTabs();
    // After #syncContextTabs: the first transaction that enters a table is
    // also the one that appends the Table Layout panel — the combos only
    // exist from that pass on. The drawing Size combos ride the same pass.
    this.#syncCellSize();
    this.#syncDrawingSize();
    // Selection-sensitive greying: the arrange group's liveness depends on
    // what the selection points at, which no static pass sees.
    this.#syncArrangeGreying();
    this.#syncFormatButtons();
    this.#syncDrawingMenus();
    this.#updateStatus();
  }

  #syncFontControls(): void {
    const editor = this.#activeEditor();
    if (!editor) return;
    const stylesEditor = this.editor;
    // Resolve font + size in one pass through the style inheritance chain
    // (direct run props → paragraph style → basedOn → document defaults).
    const { font, size } = effectiveRunProps(
      stylesEditor ? this.#docStyles(stylesEditor) : null,
      this.#currentStyleId(editor),
      editor.getAttributes("textStyle"),
    );
    const fontDisplay = font ?? "";
    const sizeDisplay = size != null ? String(size) : "";
    const fontCb = this.shadowRoot?.querySelector<HTMLElement>(
      'docen-ribbon-combobox[event="font-name"]',
    );
    const sizeCb = this.shadowRoot?.querySelector<HTMLElement>(
      'docen-ribbon-combobox[event="font-size"]',
    );
    if (fontCb && fontCb.getAttribute("value") !== fontDisplay) {
      fontCb.setAttribute("value", fontDisplay);
    }
    if (sizeCb && sizeCb.getAttribute("value") !== sizeDisplay) {
      sizeCb.setAttribute("value", sizeDisplay);
    }
  }

  /** The loaded document's styles model (doc.attrs.styles), or null. */
  #docStyles(editor: Editor): StylesOptions | null {
    return (editor.state.doc.attrs?.styles as StylesOptions | undefined) ?? null;
  }

  /** A style's display name: built-in styles show Word's localized name
   *  (BUILT_IN_STYLE_KEYS), everything else shows the document's own name
   *  (the id as the fallback). */
  #styleDisplayName(id: string, name: unknown): string {
    const key = id.toLowerCase();
    const builtin = BUILT_IN_STYLE_KEYS[key];
    // A renamed built-in (explicit name off the OOXML default) shows as-is;
    // otherwise the built-in key localizes.
    const def = BUILT_IN_DEFAULT_NAMES[key];
    if (
      def &&
      typeof name === "string" &&
      name.trim() &&
      name.trim().toLowerCase() !== def.toLowerCase()
    )
      return name.trim();
    if (builtin) return t(builtin, this);
    return typeof name === "string" && name ? name : id;
  }

  /** The paragraph-style id at the caret (the HeadingLevel literal carried on
   *  `heading` for heading paragraphs, the pStyle id on `style` otherwise). */
  #currentStyleId(editor: Editor): string | null {
    const attrs = editor.getAttributes("paragraph") as {
      heading?: unknown;
      style?: unknown;
    };
    if (typeof attrs.heading === "string" && attrs.heading) return attrs.heading;
    if (typeof attrs.style === "string" && attrs.style) return attrs.style;
    return null;
  }

  /** Mirror the paragraph style at the caret into the Styles gallery — its
   *  value is the current paragraph's style id (the HeadingLevel literal
   *  carried on `heading` for heading paragraphs, the pStyle id on `style`
   *  otherwise, or "Normal" when the paragraph carries none). The gallery
   *  outlines the entry matching the value (Word's applied-style card). */
  #syncStyleControl(): void {
    const editor = this.#activeEditor();
    if (!editor) return;
    const stylesEditor = this.editor;
    const value = this.#currentStyleId(editor) || "Normal";
    const cb = this.shadowRoot?.querySelector<HTMLElement>('docen-ribbon-gallery[event="style"]');
    if (cb && cb.getAttribute("value") !== value) cb.setAttribute("value", value);
    // The cards carry each style's effective formatting, so the items must
    // track the document's styles model — the ribbon template bakes one
    // snapshot at build time (usually before the document loads). Rebuild only
    // when the model object is replaced (load / style-set switch / modify
    // style): the identity guard keeps caret-only transactions from
    // recomputing the basedOn merges.
    const styles = stylesEditor ? this.#docStyles(stylesEditor) : null;
    if (cb && styles && styles !== this.#galleryStyles) {
      this.#galleryStyles = styles;
      const items = styleGalleryItems(styles).map((item) => {
        const text = this.#styleDisplayName(item.value ?? "", item.text);
        // The card renders preview.text (the label inside the card), item.text
        // is the menu/tooltip name — both follow the same display naming.
        return { ...item, text, preview: { ...item.preview, text } };
      });
      cb.setAttribute("items", JSON.stringify(items));
    }
    // The Styles pane's highlight follows the caret's paragraph style.
    const pane = this.shadowRoot?.querySelector("docen-styles-pane") as
      | (HTMLElement & { setCurrent(id: string): void })
      | null;
    pane?.setCurrent(value);
  }

  /** The styles model identity currently rendered into the Styles gallery —
   *  skips the rebuild until the model object is replaced. */
  #galleryStyles?: StylesOptions;

  // ── Styles pane / Modify Style dialog / Style Inspector ──────────────────

  /** The styles model as the document opened with — the Design tab's style-set
   *  gallery restores it from here ("default" entry). */
  #stylesSnapshot: string | null = null;

  /** Build the Styles pane's list from the document's styles model: every
   *  paragraph style (custom + built-in named), each row previewed with the
   *  formatting its basedOn chain merges to. */
  #renderStylesPane(): void {
    const pane = this.shadowRoot?.querySelector("docen-styles-pane") as
      | (HTMLElement & { renderStyles(state: StylesPaneState): void })
      | null;
    const editor = this.editor;
    if (!pane || !editor) return;
    const styles = this.#docStyles(editor);
    const byId = styles ? indexParagraphStyles(styles) : new Map();
    const entries = [...byId.entries()].map(([id, style]) => {
      const run = mergeStyleChain(byId, id).run as Record<string, unknown>;
      return {
        id,
        name: this.#styleDisplayName(id, style.name),
        preview: {
          font: typeof run.font === "string" ? run.font : undefined,
          size: typeof run.size === "number" ? run.size : undefined,
          bold: run.bold === true,
          italic: run.italic === true,
          color: typeof run.color === "string" ? run.color : undefined,
          underline: !!run.underline,
        },
      };
    });
    // A paragraph without heading/pStyle attrs carries the document's default
    // paragraph style (Word highlights "Normal" in that case).
    const currentId =
      this.#currentStyleId(editor) ??
      defaultParagraphStyleId(styles) ??
      (byId.has("Normal") ? "Normal" : "");
    pane.renderStyles({ entries, currentId });
  }

  /** Push the selection's style stack to the pane's inspector view: the
   *  paragraph style, the hyperlink character style (the docx editing model
   *  has no other character-style carrier), and the run marks at the
   *  selection as the direct-formatting list. */
  #renderStylesInspector(): void {
    const pane = this.shadowRoot?.querySelector("docen-styles-pane") as
      | (HTMLElement & { renderInspector(data: StylesInspectorData): void })
      | null;
    const editor = this.editor;
    if (!pane || !editor) return;
    const styles = this.#docStyles(editor);
    const byId = styles ? indexParagraphStyles(styles) : new Map();
    const styleId = this.#currentStyleId(editor);
    const marks = editor.state.selection.$from.marks();
    const characterStyle = marks.some((m) => m.type.name === "link")
      ? t("styleName.hyperlink", this)
      : null;
    const direct: string[] = [];
    for (const mark of marks) {
      const attrs = mark.attrs as Record<string, unknown>;
      if (mark.type.name === "textStyle") {
        const { font, size, color } = attrs;
        if (typeof font === "string") direct.push(`${t("fontDialog.font", this)}: ${font}`);
        if (typeof size === "number") direct.push(`${t("fontDialog.size", this)}: ${size} pt`);
        if (typeof color === "string")
          direct.push(`${t("modifyStyleDialog.color", this)}: #${color}`);
        continue;
      }
      const label = MARK_LABELS[mark.type.name];
      if (label) direct.push(t(label, this));
    }
    pane.renderInspector({
      paragraphStyle: styleId
        ? this.#styleDisplayName(styleId, byId.get(styleId)?.name)
        : t("styleName.normal", this),
      characterStyle,
      direct,
    });
  }

  /** Prefill and open the Modify Style dialog for one style. The fields read
   *  the style's OWN definition (not the merged chain) — Word shows what the
   *  style itself says, leaving inherited values blank. */
  #openModifyStyle(id: string): void {
    const dialog = this.shadowRoot?.querySelector("docen-modify-style-dialog") as
      | (HTMLElement & { show(state: ModifyStyleState): void })
      | null;
    const editor = this.editor;
    if (!dialog || !editor || !id) return;
    const styles = this.#docStyles(editor);
    const byId = styles ? indexParagraphStyles(styles) : new Map();
    const style = byId.get(id);
    const run = (style?.run ?? {}) as Record<string, unknown>;
    const underline = run.underline as { type?: unknown } | undefined;
    // The w:pPr block only exists on the paragraph side of the StyleEntry union.
    const paragraph = (style as { paragraph?: Record<string, unknown> } | undefined)?.paragraph;
    const spacing = (paragraph?.spacing ?? {}) as Record<string, unknown>;
    const indent = (paragraph?.indent ?? {}) as Record<string, unknown>;
    const choices: StyleChoice[] = [...byId.entries()]
      .map(([cid, cs]) => ({ id: cid, name: this.#styleDisplayName(cid, cs.name) }))
      .sort((a, b) => a.name.localeCompare(b.name));
    const color = run.color as string | { val?: unknown } | undefined;
    // The line buttons are multiples (240ths of a line); the atLeast/exact
    // rules have no button and stay blank (the Paragraph dialog edits them).
    const lineMultiple = spacing.lineRule == null || spacing.lineRule === "auto";
    const state: ModifyStyleState = {
      id,
      name: this.#styleDisplayName(id, style?.name),
      choices,
      basedOn: (style?.basedOn as string | undefined) ?? null,
      next: (style?.next as string | undefined) ?? null,
      font: resolveFontName(run.font),
      size: typeof run.size === "number" ? run.size : null,
      bold: run.bold === true,
      italic: run.italic === true,
      underline: underline?.type != null,
      color: typeof color === "string" ? color : typeof color?.val === "string" ? color.val : null,
      alignment: (paragraph?.alignment as string | undefined) ?? null,
      lineSpacing: lineMultiple && typeof spacing.line === "number" ? spacing.line : null,
      indentLeft: typeof indent.left === "number" ? indent.left : null,
      indentRight: typeof indent.right === "number" ? indent.right : null,
      spacingBefore: typeof spacing.before === "number" ? spacing.before : null,
      spacingAfter: typeof spacing.after === "number" ? spacing.after : null,
      quickFormat: (style as { quickFormat?: boolean } | undefined)?.quickFormat === true,
      autoRedefine: (style as { autoRedefine?: boolean } | undefined)?.autoRedefine === true,
      // The gallery's merged effective run (basedOn chain + docDefaults) is
      // also the preview's formatting — same source, same CSS.
      previewCss: styleGalleryItems(styles).find((item) => item.value === id)?.preview?.css,
    };
    state.description = this.#styleDescription(state, byId);
    dialog.show(state);
  }

  /** The description under the preview — the style's own definition read out
   *  the way Word's description box does: the basedOn/next pointers, then the
   *  comma list of the formatting this dialog edits. */
  #styleDescription(state: ModifyStyleState, byId: Map<string, StyleEntry>): string {
    const styleName = (sid: string | null): string | null => {
      if (!sid) return null;
      const entry = byId.get(sid);
      return entry ? this.#styleDisplayName(sid, entry.name) : sid;
    };
    const lines: string[] = [];
    const basedOn = styleName(state.basedOn);
    const next = styleName(state.next);
    if (basedOn) lines.push(`${t("modifyStyleDialog.basedOn", this)} ${basedOn}`);
    if (next) lines.push(`${t("modifyStyleDialog.next", this)} ${next}`);
    const parts: string[] = [];
    if (state.font) parts.push(state.font);
    if (state.size != null) parts.push(`${state.size} ${t("unit.pt", this)}`);
    if (state.bold) parts.push(t("ribbon.cmd.bold", this));
    if (state.italic) parts.push(t("ribbon.cmd.italic", this));
    if (state.underline) parts.push(t("ribbon.cmd.underline", this));
    if (state.color) parts.push(`#${state.color}`);
    const alignKeys: Record<string, string> = {
      center: "ribbon.cmd.align-center",
      right: "ribbon.cmd.align-right",
      both: "ribbon.cmd.justify",
      left: "ribbon.cmd.align-left",
    };
    if (state.alignment) parts.push(t(alignKeys[state.alignment] ?? "ribbon.cmd.align-left", this));
    const lineKeys: Record<number, string> = {
      240: "modifyStyleDialog.lineSingle",
      360: "modifyStyleDialog.line15",
      480: "modifyStyleDialog.lineDouble",
    };
    if (state.lineSpacing != null) {
      const key = lineKeys[state.lineSpacing];
      parts.push(
        key ? t(key, this) : `${state.lineSpacing / 240} ${t("modifyStyleDialog.lineTimes", this)}`,
      );
    }
    if (state.spacingBefore != null)
      parts.push(
        `${t("modifyStyleDialog.before", this)} ${state.spacingBefore / 20} ${t("unit.pt", this)}`,
      );
    if (state.spacingAfter != null)
      parts.push(
        `${t("modifyStyleDialog.after", this)} ${state.spacingAfter / 20} ${t("unit.pt", this)}`,
      );
    if (parts.length) lines.push(parts.join(", "));
    return lines.join("\n");
  }

  /** The Modify Style dialog's Format > Font/Paragraph — open that dialog in
   *  style mode: the fields prefill from the style's own definition and OK
   *  retargets the style (`data-for-style` marker read by the OK routers).
   *  The Modify Style dialog stays open underneath (both are native modal
   *  dialogs; closing the child restores it, mid-edit fields intact). */
  #openStyleFormat(id: string, target: "font" | "paragraph"): void {
    const editor = this.editor;
    if (!editor || !id) return;
    const styles = this.#docStyles(editor);
    const style = styles ? indexParagraphStyles(styles).get(id) : undefined;
    if (target === "paragraph") {
      const dialog = this.shadowRoot?.querySelector("docen-paragraph-dialog") as
        | (HTMLElement & {
            show(attrs?: Record<string, unknown>, opts?: { styleId?: string }): void;
          })
        | null;
      // StyleEntry unions the paragraph/character shapes — the w:pPr block
      // only exists on the paragraph side.
      const paragraph = (style as { paragraph?: Record<string, unknown> } | undefined)?.paragraph;
      dialog?.show(paragraph ?? {}, { styleId: id });
    } else {
      const dialog = this.shadowRoot?.querySelector("docen-font-dialog") as
        | (HTMLElement & { show(state: FontDialogPatch, opts?: { styleId?: string }): void })
        | null;
      dialog?.show(fontPatchOfRun((style?.run ?? {}) as Record<string, unknown>), { styleId: id });
    }
  }

  /** The Paragraph dialog's OK — a style-target open (Format > Paragraph)
   *  restamps the style's definition; the regular open stamps the selection
   *  (DialogCommands' path). */
  readonly #onParagraphDialogOk = (event: Event): void => {
    const patch = (event as CustomEvent<ParagraphDialogPatch>).detail;
    const dialog = this.shadowRoot?.querySelector("docen-paragraph-dialog");
    const styleId = dialog?.getAttribute("data-for-style") ?? null;
    if (styleId && patch) {
      dialog?.removeAttribute("data-for-style");
      this.editor?.commands["style-paragraph-patch"]({ id: styleId, patch });
      this.#renderStylesPane();
      this.#bridge?.focus();
      return;
    }
    this.#dialogs.onParagraphOk(event as CustomEvent<ParagraphDialogPatch>);
  };

  /** The Font dialog's OK — the style-target twin of #onParagraphDialogOk. */
  readonly #onFontDialogOk = (event: Event): void => {
    const patch = (event as CustomEvent<FontDialogPatch>).detail;
    const dialog = this.shadowRoot?.querySelector("docen-font-dialog");
    const styleId = dialog?.getAttribute("data-for-style") ?? null;
    if (styleId && patch) {
      dialog?.removeAttribute("data-for-style");
      this.editor?.commands["style-run-patch"]({ id: styleId, props: fontRunPropsOf(patch) });
      this.#renderStylesPane();
      this.#bridge?.focus();
      return;
    }
    this.#dialogs.onFontOk(event as CustomEvent<FontDialogPatch>);
  };

  /** A ribbon gallery's right-click — only the Styles gallery routes it
   *  today: Modify the right-clicked style (Word's gallery context entry). */
  readonly #onItemContext = (event: Event): void => {
    const detail = (event as CustomEvent<{ event?: string; value?: string }>).detail;
    if (detail?.event === "style" && detail.value) this.#openModifyStyle(detail.value);
  };

  /** Capture the opened styles model (called from #renderDoc). */
  #snapshotStyles(): void {
    const styles = this.editor ? this.#docStyles(this.editor) : null;
    this.#stylesSnapshot = styles ? JSON.stringify(styles) : null;
  }

  /** Restore the styles model captured at open (the style-set gallery's
   *  "document default" entry) — the same doc-attrs write path as
   *  #applyStylesAttr, so the restore rides undo and re-renders chrome. */
  #restoreStylesSnapshot(): void {
    const editor = this.editor;
    if (!editor || this.#stylesSnapshot === null) return;
    editor.view.dispatch(
      editor.state.tr.setDocAttribute("styles", JSON.parse(this.#stylesSnapshot)),
    );
    this.#renderChrome();
  }

  async connectedCallback(): Promise<void> {
    super.connectedCallback();
    // Forward this host's `lang` attribute to the internal <docen-workspace>
    // so resolveLang (scoped to docen-workspace) honors <docen-document lang>,
    // not just <html lang>. See #syncLang for why MutationObserver, not @attr.
    this.#langObserver = new MutationObserver(() => this.#syncLang());
    this.#langObserver.observe(this, { attributes: true, attributeFilter: ["lang"] });
    this.#syncLang();
    await registerComponents();
    applyTheme(resolveTheme(this.getAttribute("theme")));

    this.#fileInput = this.shadowRoot!.querySelector<HTMLInputElement>("#file-input")!;
    this.#imageInput = this.shadowRoot!.querySelector<HTMLInputElement>("#image-input")!;
    this.#pictureInput = this.shadowRoot!.querySelector<HTMLInputElement>("#picture-input")!;
    this.#renderChrome();
    // Once attributes: initial task-pane visibility (Office `setStartupBehavior`
    // equivalent). Absent → closed; present → open. Read once on connect —
    // runtime toggles go through showTaskpane/hideTaskpane.
    this.#setTaskpane("navigation", this.hasAttribute("navigation-pane"));
    this.#setTaskpane("properties", this.hasAttribute("properties-pane"));
    // Once attribute: initial zoom level (percent). Runtime zoom goes through
    // setZoom / the status-bar slider / Ctrl+ -/=/0.
    const initialZoom = this.getAttribute("zoom");
    if (initialZoom) this.#setZoom(Number(initialZoom) || 100);
    this.shadowRoot
      ?.querySelector<HTMLElement>("docen-status-bar")
      ?.addEventListener("zoom:change", this.#onZoomChange as EventListener);
    // The proofing surfaces: the status-bar book opens the pane; the pane's
    // actions (replace/ignore/add/step) come back as events.
    this.shadowRoot
      ?.querySelector<HTMLElement>("docen-status-bar")
      ?.addEventListener("spellcheck:open", () =>
        this.#onCommand(new CustomEvent("command", { detail: { event: "spell-check" } })),
      );
    this.shadowRoot
      ?.querySelector<HTMLElement>("docen-spelling-pane")
      ?.addEventListener("spelling:replace", ((event: CustomEvent<string>) =>
        this.#spelling.replace(event.detail)) as EventListener);
    this.shadowRoot
      ?.querySelector<HTMLElement>("docen-spelling-pane")
      ?.addEventListener("spelling:ignore-once", () => this.#spelling.ignore("once"));
    this.shadowRoot
      ?.querySelector<HTMLElement>("docen-spelling-pane")
      ?.addEventListener("spelling:ignore-all", () => this.#spelling.ignoreAll());
    this.shadowRoot
      ?.querySelector<HTMLElement>("docen-spelling-pane")
      ?.addEventListener("spelling:add", () => this.#spelling.ignore("add"));
    this.shadowRoot
      ?.querySelector<HTMLElement>("docen-spelling-pane")
      ?.addEventListener("spelling:nav", ((event: CustomEvent<number>) =>
        this.#spelling.goto(this.#spelling.activeIndex() + event.detail)) as EventListener);

    this.#stageHost = this.shadowRoot!.querySelector<HTMLElement>(".docen-canvas") ?? undefined;
    this.#stageHost?.addEventListener("wheel", this.#onWheel as EventListener, {
      capture: true,
      passive: false,
    });
    if (!this.#stageHost) return;

    // Fonts must be loaded before the pipeline measures, else the layout
    // drifts from the browser's actual font metrics.
    await document.fonts?.ready;

    const contentAttr = this.getAttribute("content");
    // Declarative section-properties / styles (JSON) seed doc-level attrs so a
    // host can bootstrap page setup + named styles without openDOCX/setJSON.
    const initAttrs = this.#readInitAttrs();
    // The content attribute accepts Tiptap JSON only; a malformed string
    // mounts an empty document rather than throwing mid-connection.
    let baseDoc = {} as JSONContent;
    if (contentAttr) {
      try {
        baseDoc = JSON.parse(contentAttr) as JSONContent;
      } catch {
        console.warn("[docen-document] content attribute is not valid JSON — ignored");
      }
    }
    const seeded =
      Object.keys(initAttrs).length > 0
        ? { ...baseDoc, attrs: { ...baseDoc.attrs, ...initAttrs } }
        : baseDoc;
    // Fill office-open's document-level defaults (the built-in style library +
    // page geometry + docGrid linePitch) so a freshly mounted document matches
    // what export produces. Host-declared initAttrs win — normalizeDocument
    // shallow-merges user attrs over the defaults.
    const initialDoc =
      (seeded.attrs as { sectionProperties?: unknown } | undefined)?.sectionProperties == null
        ? normalizeDocument(seeded)
        : seeded;
    // The default document add-in contributes the engine extensions + every
    // wired ribbon command. Registered before the editor mounts so its
    // extensions seed the schema. Ribbon events route straight to the engine
    // (editor.commands.<event>), not addin.commands.
    const defaultAddin = createDefaultAddin({
      onOutlineUpdate: (anchors) => this.#navigation.renderOutline(anchors),
    });
    this.addAddin(defaultAddin);
    // Declarative external add-ins (JSON `addins` attribute) register after the
    // default so their ribbon tabs append to the built-ins via mergeRibbonSchema.
    this.#applyAddinsAttr();

    this.#bridge = mountEditBridge({
      host: this.#stageHost,
      // The textarea must live outside docen-context-menu (fluent-menu eats
      // Space/Enter) — the input layer at the shadow root is menu-free.
      inputHost: this.shadowRoot!.querySelector<HTMLElement>(".input-layer")!,
      content: initialDoc,
      onDoc: (json) => this.#renderDoc(json),
      markdown: () => this.#markdown,
      pageHost: (page) => this.#stage?.slotAt(page)?.parentElement ?? null,
      extensions: [...docxExtensions, ...(defaultAddin.extensions ?? [])],
      scale: () => this.#stage?.scale() ?? 1,
      frontFloats: (page) => this.#stage?.frontFloatBoxes(page) ?? [],
      // Word's paste-options bar hangs after every rich paste; the clipboard
      // pane collects each in-editor copy/cut.
      onRichPaste: (source) => this.#clipboard.showPasteOptions(source),
      onClipboardCollect: (item) => this.#clipboard.collect(item),
      // Header/footer edit stories — the bridge routes band double-clicks
      // here; the host owns the slots' persistence (attrs on the doc node or
      // the section's last paragraph).
      story: {
        geometry: (kind, page) => {
          const stage = this.#stage;
          const band = stage?.furnitureBand(kind, page);
          if (!stage || !band) return null;
          return {
            stack: stage.furnitureStack(kind, page),
            band,
            slot: stage.slotOfPage(page),
          };
        },
        read: (kind, slot, page) => this.#readStorySource(kind, slot, page),
        entered: (kind, slot, page) => {
          this.#storyKind = kind;
          this.#storyPage = page;
          this.#storySection = this.#sectionOfPage[page] ?? 0;
          this.#stage?.setStoryEdit({
            kind,
            label: t(kind === "header" ? "story.header" : "story.footer", this),
          });
          this.#showHeaderFooterContextTab();
          // Word re-checks against the story being edited. entered() runs
          // before the bridge registers the story (the strut's onDoc needs
          // the story kind set), so the check must wait out the synchronous
          // entry — by then the active editor is the story, or (rolled back
          // entry) the body again.
          queueMicrotask(() => this.#spelling.run());
        },
        onDoc: (kind, slot, json) => this.#renderStoryFurniture(kind, slot, json),
        onActivity: () => this.#syncEditorChrome(),
        exit: ({ kind, slot, json, dirty }) => this.#exitStory(kind, slot, json, dirty),
      },
      // Drawing selection — the stage's painted-box hit table resolves the
      // click; the caret map pairs the hit's host paragraph to the PM
      // position, and the index-th drawing node inside it becomes the
      // NodeSelection (projectDrawings collects drawings in run order, the
      // same order the paragraph's content carries the nodes).
      drawingAt: (page, lx, ly) => this.#stage?.drawingAt(page, lx, ly) ?? null,
      drawingSelection: (hit, enter) =>
        this.#drawingNodePos(hit.para, hit.index, hit.kind, hit.childPath, enter),
      chartPartBoxes: (para, index, kind) => this.#stage?.chartPartBoxesOf(para, index, kind) ?? [],
      shapeTextStacks: () => this.#stage?.allShapeTextStacks() ?? [],
      shapeResolve: (host) => {
        const pos = this.#drawingNodePos(host.para, host.index, "drawing");
        const doc = this.#bridge?.editor.state.doc;
        // A group-interior stack pairs with the member wpsShape the childPath
        // addresses — no selection gate (registration is a render-time pass).
        const target =
          pos != null && doc && host.childPath?.length
            ? descendGroupChild(doc, pos, host.childPath)
            : pos;
        const node = target != null && doc ? doc.nodeAt(target) : null;
        return target != null && node ? { pos: target, node } : null;
      },
      drawingBoxOf: (para, index, kind, childPath) => {
        const stage = this.#stage;
        const hit = stage?.drawingBoxOf(para, index, kind, childPath) ?? null;
        if (hit || !stage) return hit;
        // A write-back (a resize) re-laid the doc and re-objected every
        // paragraph — the caller's hit reference is stale. Re-resolve the
        // PM selection (still a NodeSelection on the same drawing) against
        // the fresh boxes so the frame follows the resized picture.
        const sel = this.editor?.state.selection;
        if (!(sel instanceof NodeSelection)) return null;
        return (
          stage
            .drawingBoxes()
            .find(
              (box) =>
                !box.chartPart &&
                this.#drawingNodePos(box.para, box.index, box.kind, box.childPath) === sel.from,
            ) ?? null
        );
      },
      // `#name` links are bookmark anchors — the host owns the in-page jump.
      onInternalAnchor: (name) => this.#jumpToBookmark(name),
      // The border painter's armed state and its commit (Table Design →
      // Draw Border): a sweep's crossed edges ride one paint/erase command,
      // the pen merged from the host's pen state.
      borderPaint: () => ({ active: this.#borderPainting, eraser: this.#borderErase }),
      formatPaint: () => this.hasAttribute("format-painter"),
      // The Shapes drawer (Insert → Shapes): the armed preset rides the ghost
      // drag; the commit lands the shape run at the rect (page-local px).
      shapeDraw: () => this.#armedShape,
      applyShapeDraw: (rect) => {
        const preset = this.#armedShape ?? "rect";
        // Word's default: one draw returns the pointer to the selection tool
        // (consecutive draws need another Shapes pick, or Esc never fires).
        this.#stopShapeDrawing();
        this.#insertShapeAt(preset, rect);
      },
      applyBorderPaint: (sides) => {
        const editor = this.#bridge?.activeEditor() ?? this.editor;
        if (!editor || !this.#borderPainting || !sides.length) return;
        if (this.#borderErase) {
          editor.commands["erase-cell-border"](JSON.stringify({ sides }));
        } else {
          editor.commands["paint-cell-border"](JSON.stringify({ sides, pen: this.#pen }));
        }
      },
    });
    if (this.getAttribute("editable") === "false") this.#bridge.editor.setEditable(false);
    // First paint + caret map feed (transactions re-render via the bridge's
    // raf-merged onDoc from here on).
    this.#snapshotStyles();
    this.#renderDoc(initialDoc);

    // Mirror the caret's font/size into the ribbon comboboxes (Word behavior).
    this.#setupFontSync();

    // command = ribbon buttons; change = menu items + auto-save switch. Listen
    // on the shadow root so non-composed Fluent events (menu-item "change")
    // reach us, not just composed ones (ribbon "command").
    this.shadowRoot!.addEventListener("command", this.#onCommand as EventListener);
    // Ribbon gallery right-click (Word's gallery context entry) — only the
    // Styles gallery routes it today: Modify the right-clicked style.
    this.shadowRoot!.addEventListener("item-context", this.#onItemContext as EventListener);
    this.shadowRoot!.addEventListener("change", this.#onChange as EventListener);
    // Right-click → Word's context menu. Captured on the shadow root so the
    // items are built before <docen-context-menu>'s own capture handler opens
    // the Fluent menu (capture runs outermost-first).
    this.shadowRoot!.addEventListener("contextmenu", this.#onContextMenu as EventListener, true);
    // QAT undo/redo history flyouts — click delegation on the shadow root (the
    // title bar is re-stamped per #renderChrome): a caret trigger fills its
    // list with the live depths, an entry rewinds/advances that many steps.
    this.shadowRoot!.addEventListener("click", this.#onHistoryClick as EventListener);
    this.#fileInput.addEventListener("change", this.#onFileChange);
    this.#imageInput.addEventListener("change", this.#onImageChange);
    this.#pictureInput.addEventListener("change", this.#onPictureChange);
    // Outline (Headings tab) → jump to the clicked heading.
    this.shadowRoot!.querySelector("docen-outline")?.addEventListener(
      "outline:select",
      this.#navigation.onOutlineSelect as EventListener,
    );
    // Nav-pane search → Find (live highlight, next/prev, results count).
    this.addEventListener("navigation:search", this.#navigation.onSearch as EventListener);
    this.addEventListener("navigation:find", this.#navigation.onFind as EventListener);
    // Comments pane → create/cancel (compose box), select (scroll to range),
    // update/delete (inline card actions), reply/resolve (thread actions).
    this.addEventListener("comment:create", this.#comments.onCommentCreate as EventListener);
    this.addEventListener("comment:cancel", this.#comments.onCommentCancel as EventListener);
    this.addEventListener("comment:select", this.#comments.onCommentSelect as EventListener);
    this.addEventListener("comment:update", this.#comments.onCommentUpdate as EventListener);
    this.addEventListener("comment:delete", this.#comments.onCommentDelete as EventListener);
    this.addEventListener("comment:reply", this.#comments.onCommentReply as EventListener);
    this.addEventListener("comment:resolve", this.#comments.onCommentResolve as EventListener);
    // Reviewing pane → select (scroll to the revision), accept/reject (the
    // by-id command form — one transaction per card action).
    this.addEventListener("revision:select", this.#revisions.onRevisionSelect as EventListener);
    this.addEventListener("revision:accept", this.#revisions.onRevisionAccept as EventListener);
    this.addEventListener("revision:reject", this.#revisions.onRevisionReject as EventListener);
    // Office Clipboard pane → paste one entry / paste all / clear.
    this.addEventListener("clipboard:paste", this.#clipboard.onPanePaste as EventListener);
    this.addEventListener("clipboard:paste-all", this.#clipboard.onPanePasteAll as EventListener);
    this.addEventListener("clipboard:clear", this.#clipboard.onPaneClear as EventListener);
    // Styles pane → apply a style / open Modify Style / switch to the
    // inspector view (which pushes fresh data back).
    this.shadowRoot!.querySelector("docen-styles-pane")?.addEventListener("style-apply", ((
      event: CustomEvent<string>,
    ) => {
      (this.#bridge?.activeEditor() ?? this.editor)?.commands.style(event.detail);
      this.#bridge?.focus();
    }) as EventListener);
    this.shadowRoot!.querySelector("docen-styles-pane")?.addEventListener("modify-style", ((
      event: CustomEvent<string>,
    ) => this.#openModifyStyle(event.detail)) as EventListener);
    this.shadowRoot!.querySelector("docen-styles-pane")?.addEventListener("view", ((event) => {
      if ((event as CustomEvent<string>).detail === "inspector") this.#renderStylesInspector();
      else this.#renderStylesPane();
    }) as EventListener);
    // Modify Style dialog — stamp the patched definition (the modify-style
    // command rides the undo history) and re-render the pane so the row
    // previews follow the new formatting.
    this.shadowRoot!.querySelector("docen-modify-style-dialog")?.addEventListener(
      "modify-style:ok",
      ((event: CustomEvent<ModifyStylePatch>) => {
        this.editor?.commands["modify-style"](event.detail);
        this.#renderStylesPane();
        this.#bridge?.focus();
      }) as EventListener,
    );
    // Modify Style dialog's Format > Font/Paragraph — open that dialog
    // against the style being modified (the detail carries its id).
    this.shadowRoot!.querySelector("docen-modify-style-dialog")?.addEventListener(
      "modify-style:format",
      ((event: CustomEvent<{ id: string; target: "font" | "paragraph" }>) =>
        this.#openStyleFormat(event.detail.id, event.detail.target)) as EventListener,
    );
    // Click a Results entry → jump to that match (delegated on the container).
    this.shadowRoot!.querySelector(".search-results")?.addEventListener(
      "click",
      this.#navigation.onSearchResultClick as EventListener,
    );
    // Find & Replace dialog → Replace / Replace All (prosemirror-search).
    this.shadowRoot!.querySelector("docen-find-replace-dialog")?.addEventListener(
      "find-replace:action",
      this.#navigation.onFindReplace as EventListener,
    );
    // Options dialog — ok (UI language + theme).
    this.shadowRoot!.querySelector("docen-options-dialog")?.addEventListener(
      "options:ok",
      this.#onOptionsOk as EventListener,
    );
    // Footnote/endnote settings dialog — ok (document-level numbering).
    this.shadowRoot!.querySelector("docen-note-settings-dialog")?.addEventListener(
      "note-settings:ok",
      this.onNoteSettingsOk as EventListener,
    );
    // Line Numbering Options dialog — ok (current section's w:lnNumType).
    this.shadowRoot!.querySelector("docen-line-numbers-dialog")?.addEventListener(
      "line-numbers:ok",
      this.#sections.onLineNumbersOk as EventListener,
    );
    // Page Number Format dialog — ok (current section's w:pgNumType).
    this.shadowRoot!.querySelector("docen-page-number-format-dialog")?.addEventListener(
      "page-number-format:ok",
      this.#sections.onPageNumberFormatOk as EventListener,
    );
    // Document Inspector (检查问题) — the findings dialog's removal buttons.
    this.shadowRoot!.querySelector("docen-inspect-dialog")?.addEventListener(
      "inspect:clear-comments",
      this.#onInspect as EventListener,
    );
    this.shadowRoot!.querySelector("docen-inspect-dialog")?.addEventListener(
      "inspect:accept-revisions",
      this.#onInspect as EventListener,
    );
    // Language dialog — commit the selection's proofing language (w:lang).
    this.shadowRoot!.querySelector("docen-language-dialog")?.addEventListener(
      "language:ok",
      this.#dialogs.onLanguageOk as EventListener,
    );
    // Date and Time dialog — insert the picked format (static text or a DATE
    // field when "update automatically" is checked).
    this.shadowRoot!.querySelector("docen-date-time-dialog")?.addEventListener(
      "date-time:insert",
      ((event: CustomEvent<{ text: string; instruction?: string }>) =>
        this.#insertDateTime(event.detail)) as EventListener,
    );
    // Custom Table of Contents dialog — insert the TOC with the picked level
    // window / leader / page-number shape, then repaginate-and-update (the
    // same post-insert pass as the plain toc command).
    this.shadowRoot!.querySelector("docen-toc-dialog")?.addEventListener("toc:ok", ((
      event: CustomEvent<{
        headingRange: string;
        leader: string;
        showPageNumbers: boolean;
        alignPageNumbers: boolean;
      }>,
    ) => this.#insertCustomToc(event.detail)) as EventListener);
    // Phonetic guide dialog — split the selection into per-character ruby
    // runs, or strip the guides off it.
    this.shadowRoot!.querySelector("docen-phonetic-dialog")?.addEventListener(
      "phonetic:ok",
      this.#dialogs.onPhoneticOk as EventListener,
    );
    this.shadowRoot!.querySelector("docen-phonetic-dialog")?.addEventListener(
      "phonetic:clear",
      this.#dialogs.onPhoneticClear as EventListener,
    );
    // Two Lines in One dialog — pack the selection's text into two half-size
    // lines (双行合一 / 合并字符).
    this.shadowRoot!.querySelector("docen-two-in-one-dialog")?.addEventListener(
      "two-in-one:ok",
      this.#dialogs.onTwoInOneOk as EventListener,
    );
    // Define New Multilevel List dialog — register the levels as a document
    // numbering definition and stamp the selection with it.
    this.shadowRoot!.querySelector("docen-define-list-dialog")?.addEventListener(
      "define-list:ok",
      this.#dialogs.onDefineListOk as EventListener,
    );
    // Caption dialog — seed a Caption-styled paragraph with a SEQ field next
    // to the caret's paragraph.
    this.shadowRoot!.querySelector("docen-caption-dialog")?.addEventListener(
      "caption:ok",
      this.#dialogs.onCaptionOk as EventListener,
    );
    // Note dialog — insert a footnote/endnote reference at the caret (or
    // rewrite the referenced note's body, when opened from the context menu).
    this.shadowRoot!.querySelector("docen-note-dialog")?.addEventListener(
      "note:ok",
      this.#dialogs.onNoteOk as EventListener,
    );
    // Field dialog — insert a field atom at the caret (or rewrite the
    // referenced field's instruction + cache, when opened from the context
    // menu).
    this.shadowRoot!.querySelector("docen-field-dialog")?.addEventListener(
      "field:ok",
      this.#dialogs.onFieldOk as EventListener,
    );
    // Chart data dialog — the Edit Data grid's commit (Chart Design tab).
    this.shadowRoot!.querySelector("docen-chart-data-dialog")?.addEventListener(
      "chart:ok",
      this.#dialogs.onChartOk as EventListener,
    );
    // Compress Pictures — the OK path re-encodes the selected picture's
    // pixels (the picture-pixels command swaps the source in).
    this.shadowRoot!.querySelector("docen-compress-pictures-dialog")?.addEventListener(
      "compress:ok",
      this.#onCompressOk as EventListener,
    );
    // Cross-reference dialog — seed a cached REF/PAGEREF field at the caret.
    this.shadowRoot!.querySelector("docen-cross-reference-dialog")?.addEventListener(
      "cross-ref:ok",
      this.#dialogs.onCrossRefOk as EventListener,
    );
    // Sources dialog — write the bibliography source list (attrs.bibliography)
    // and seed a cached CITATION field at the caret.
    this.shadowRoot!.querySelector("docen-sources-dialog")?.addEventListener(
      "sources:ok",
      this.#references.onSourcesOk as EventListener,
    );
    this.shadowRoot!.querySelector("docen-sources-dialog")?.addEventListener(
      "citation:ok",
      this.#references.onCitationOk as EventListener,
    );
    // Recipients dialog — write the merge data source (attrs.recipients).
    this.shadowRoot!.querySelector("docen-recipients-dialog")?.addEventListener(
      "recipients:ok",
      this.#merge.onRecipientsOk as EventListener,
    );
    // Merge-field dialog — seed a MERGEFIELD simple field at the caret.
    this.shadowRoot!.querySelector("docen-merge-field-dialog")?.addEventListener(
      "merge-field:ok",
      this.#onMergeFieldOk as EventListener,
    );
    // Status-bar language item — open the language dialog (Word semantics).
    this.shadowRoot!.querySelector("docen-status-bar")?.addEventListener(
      "language:open",
      this.#onLanguageOpen as EventListener,
    );
    // Symbol dialog — insert the picked character at the caret.
    this.shadowRoot!.querySelector("docen-symbol-dialog")?.addEventListener(
      "symbol:insert",
      this.#onSymbolInsert as EventListener,
    );
    // Paragraph dialog — stamp the committed patch onto the selection (or the
    // targeted style when opened through the Modify Style dialog's Format).
    this.shadowRoot!.querySelector("docen-paragraph-dialog")?.addEventListener(
      "paragraph:ok",
      this.#onParagraphDialogOk as EventListener,
    );
    // Paragraph dialog's Set As Default — the patch lands on the Normal style.
    this.shadowRoot!.querySelector("docen-paragraph-dialog")?.addEventListener(
      "paragraph:default",
      this.#dialogs.onParagraphDefault as EventListener,
    );
    // Page Setup dialog — write the committed geometry into the current
    // section (the Custom Margins / More Paper Sizes entries open it).
    this.shadowRoot!.querySelector("docen-page-setup-dialog")?.addEventListener(
      "page-setup:ok",
      this.#sections.onPageSetupOk as EventListener,
    );
    // Table grid — insert the picked shape through insert-table.
    this.shadowRoot!.querySelector("docen-table-dialog")?.addEventListener(
      "table-grid:insert",
      this.#onTableInsert as EventListener,
    );
    // Columns dialog — write the committed layout into the current section.
    this.shadowRoot!.querySelector("docen-columns-dialog")?.addEventListener(
      "columns:ok",
      this.#sections.onColumnsOk as EventListener,
    );
    // Link dialog — commit the hyperlink (mark / replace / insert / remove).
    this.shadowRoot!.querySelector("docen-link-dialog")?.addEventListener(
      "link:ok",
      this.#onLinkOk as EventListener,
    );
    // Zoom dialog — apply the preset or free percent; the status-bar percent
    // click opens it.
    this.shadowRoot!.querySelector("docen-zoom-dialog")?.addEventListener(
      "zoom:ok",
      this.#onZoomOk as EventListener,
    );
    // Paste Special dialog — the format pick re-runs #paste in that mode.
    this.shadowRoot!.querySelector("docen-paste-special-dialog")?.addEventListener(
      "paste-special:ok",
      this.#onPasteSpecialOk as EventListener,
    );
    // Font dialog — stamp the committed run state onto the selection (or the
    // targeted style when opened through the Modify Style dialog's Format).
    this.shadowRoot!.querySelector("docen-font-dialog")?.addEventListener(
      "font:ok",
      this.#onFontDialogOk as EventListener,
    );
    // Table Properties dialog — rewrite the caret table's alignment/indent.
    this.shadowRoot!.querySelector("docen-table-properties-dialog")?.addEventListener(
      "table-properties:ok",
      this.#dialogs.onTablePropertiesOk as EventListener,
    );
    // Size-and-Position dialog — restamp the selected drawing's geometry.
    this.shadowRoot!.querySelector("docen-drawing-properties-dialog")?.addEventListener(
      "drawing-properties:ok",
      this.#dialogs.onDrawingPropertiesOk as EventListener,
    );
    // Borders and Shading dialog — stamp the border/page/shading tab.
    this.shadowRoot!.querySelector("docen-borders-shading-dialog")?.addEventListener(
      "borders-shading:ok",
      this.#sections.onBordersShadingOk as EventListener,
    );
    // Custom watermark dialog — clear/stamp the header watermark.
    this.shadowRoot!.querySelector("docen-watermark-dialog")?.addEventListener(
      "watermark:ok",
      this.#design.onWatermarkOk as EventListener,
    );
    // Fill Effects dialog — set/clear the page's picture fill.
    this.shadowRoot!.querySelector("docen-fill-effects-dialog")?.addEventListener(
      "fill-effects:ok",
      this.#design.onFillEffectsOk as EventListener,
    );
    this.shadowRoot!.querySelector("docen-status-bar")?.addEventListener(
      "zoom:open",
      this.#onZoomOpen as EventListener,
    );
    // Status-bar word count → the statistics dialog (Word).
    this.shadowRoot!.querySelector("docen-status-bar")?.addEventListener(
      "wordcount:open",
      this.#onWordCountOpen as EventListener,
    );
    // Status-bar view shortcuts (Word's Reading / Print Layout / Web Layout
    // buttons) — the same `view` attribute the ribbon's View tab writes.
    this.shadowRoot!.querySelector("docen-status-bar")?.addEventListener(
      "view:select",
      this.#onViewSelect as EventListener,
    );

    // Re-render header + ribbon when the page locale (<html lang>) changes.
    this.#unobserveLang = observeLang(() => this.#renderChrome());

    // Ribbon Display Options → drive browser fullscreen + status-bar hide.
    // auto-hide = Full Screen (Office); any other mode exits it.
    const ribbon = this.shadowRoot!.querySelector("docen-ribbon");
    ribbon?.addEventListener("ribbon-mode-change", this.#onRibbonModeChange);
    // Emit docen:change on every content change (autosave driver) and docen:ready
    // once the editor is live — both bubble out so a host can react.
    this.editor?.on("transaction", this.#onTransaction);
    // Selection moves repaint the anchored comment card (Word highlights the
    // card whose range the caret sits in).
    this.editor?.on("selectionUpdate", this.#comments.syncActiveCommentCard);
    this.editor?.on("selectionUpdate", this.#revisions.syncActiveRevision);
    document.addEventListener("fullscreenchange", this.#onFullscreenChange);
    this.addEventListener("keydown", this.#onZoomKey);
    this.dispatchEvent(new CustomEvent("docen:ready", { bubbles: true, composed: true }));
  }

  #slotsKeyOf(kind: StoryKind): "sectionHeaders" | "sectionFooters" {
    return kind === "header" ? "sectionHeaders" : "sectionFooters";
  }

  /** The story's source JSON — the section owning `page` holds the slots
   *  (Word: the band double-clicked edits that page's section, regardless of
   *  where the caret sits); a section without stamped slots is linked to the
   *  previous one, so the walk merges the first content found per slot, and
   *  an absent slot falls back to the default slot's (what the page displays
   *  until the edit breaks the tie). */
  #readStorySource(kind: StoryKind, slot: StorySlot, page: number): JSONContent[] {
    const editor = this.editor;
    if (!editor) return [];
    const merged: {
      default?: JSONContent[];
      first?: JSONContent[];
      even?: JSONContent[];
      odd?: JSONContent[];
    } = {};
    for (let i = this.#sectionOfPage[page] ?? 0; i >= 0; i--) {
      const pos = this.#sectPrPosOfSection(i);
      const attrs =
        pos >= 0
          ? (editor.state.doc.nodeAt(pos)?.attrs as Record<string, unknown> | undefined)
          : (editor.state.doc.attrs as Record<string, unknown> | undefined);
      const group = attrs?.[this.#slotsKeyOf(kind)] as
        | {
            default?: JSONContent[];
            first?: JSONContent[];
            even?: JSONContent[];
            odd?: JSONContent[];
          }
        | undefined;
      if (!group) continue;
      merged.default ??= group.default;
      merged.first ??= group.first;
      merged.even ??= group.even;
      merged.odd ??= group.odd;
    }
    return merged[slot] ?? merged.default ?? [];
  }

  /** A story keystroke's render path: patch the slot into a copy of the doc
   *  JSON and re-run the full pipeline — the body re-flows because the
   *  header/footer it edits pushes on it (Word: typing in a header moves the
   *  body live). The fresh furniture stack goes back to the story's map. */
  #renderStoryFurniture(kind: StoryKind, slot: StorySlot, json: JSONContent[]): void {
    const bridge = this.#bridge;
    const stage = this.#stage;
    if (!bridge || !stage || this.#storyKind !== kind) return;
    const raw = bridge.editor.getJSON();
    const key = this.#slotsKeyOf(kind);
    // The story edits the section its anchor page belongs to (Word: the band
    // double-clicked) — patch that section's slots, not the doc's: a doc-level
    // write compiles into the LAST section, and a mid-document story would
    // never reach the stack the band reads. getJSON()'s objects carry live PM
    // attrs by reference — patchSectionSlots copies along the walked path, so
    // the editor state never mutates without a transaction (no render, no
    // undo, no docen:change).
    const previousSectionOfPage = this.#sectionOfPage;
    const sectionIndex = this.#storySection >= 0 ? this.#storySection : 0;
    const patched = patchSectionSlots(raw, sectionIndex, key, slot, json);
    const doc = patched ?? {
      ...raw,
      attrs: {
        ...(raw.attrs as Record<string, unknown>),
        [key]: {
          ...((raw.attrs as Record<string, unknown>)[key] as object | undefined),
          [slot]: json,
        },
      },
    };
    const run = this.#projectAndLayout(doc);
    this.#pages = run.pages;
    this.#sectionOfPage = run.sectionOfPage;
    this.#storyPage = storyAnchorPageAfterLayout(
      previousSectionOfPage,
      run.sectionOfPage,
      sectionIndex,
      this.#storyPage,
    );
    this.#flow = run.sections[0]?.flow;
    stage.sync(run.pages, run.sections, run.sectionOfPage, run.background);
    bridge.updatePages(run.pages, this.#pageOriginOf(run.sections, run.sectionOfPage));
    const band = stage.furnitureBand(kind, this.#storyPage);
    bridge.updateStoryMap(
      band ? stage.furnitureStack(kind, this.#storyPage) : null,
      band ?? { top: 0, bottom: 0, paintY: 0 },
      this.#storyPage,
    );
    if (bridge.storyKind() === kind) {
      this.#jsonDirty = true;
      this.dispatchEvent(
        new CustomEvent("docen:change", {
          bubbles: true,
          composed: true,
          detail: { dirty: true },
        }),
      );
      if (this.#autosaveEnabled()) this.#scheduleAutosave();
    }
    // The story's transactions never cross the main editor, so the render
    // tail that schedules the body's re-check never runs for them — schedule
    // here (debounced; the check reads the active story).
    this.#spelling.schedule();
  }

  /** The doc position of the paragraph closing the given section (0-based —
   *  the Nth sectionProperties paragraph in document order), or -1 when that
   *  section closes at the body end (its sectPr lives on the doc node). */
  #sectPrPosOfSection(sectionIndex: number): number {
    const editor = this.editor;
    if (!editor) return -1;
    let seen = -1;
    let target = -1;
    editor.state.doc.descendants((node, pos) => {
      if (target >= 0) return false;
      if (
        node.type.name === "paragraph" &&
        (node.attrs as { sectionProperties?: unknown }).sectionProperties != null
      ) {
        seen++;
        if (seen === sectionIndex) {
          target = pos;
          return false;
        }
      }
      return true;
    });
    return target;
  }

  /** Write a finished story's JSON back. The story edits the section its
   *  anchor page belongs to — the caret is no address here (exiting by
   *  clicking another page's body moves it). An earlier section's slots live
   *  on its closing sectPr paragraph and go through a plain setNodeMarkup
   *  transaction — one undo step. The final section closes at the body end
   *  and its slots live on the doc node, which no step can address
   *  (nodeAt(0) is the first child) — they land through #loadDoc's state
   *  rebuild, the same path setJSON takes (history resets with it, like any
   *  document load). */
  #persistStory(kind: StoryKind, slot: StorySlot, json: JSONContent[], anchorPage: number): void {
    const bridge = this.#bridge;
    if (!bridge) return;
    const key = this.#slotsKeyOf(kind);
    const slots = (attrs: Record<string, unknown>): Record<string, unknown> => ({
      ...(attrs[key] as object | undefined),
      [slot]: json,
    });
    const sectionIndex =
      this.#storySection >= 0 ? this.#storySection : (this.#sectionOfPage[anchorPage] ?? 0);
    const target = this.#sectPrPosOfSection(sectionIndex);
    if (target < 0) {
      const attrs = bridge.editor.state.doc.attrs as Record<string, unknown>;
      bridge.editor.view.dispatch(bridge.editor.state.tr.setDocAttribute(key, slots(attrs)));
      return;
    }
    bridge.editor.commands.command(({ state: s, dispatch }) => {
      const node = s.doc.nodeAt(target)!;
      dispatch?.(
        s.tr.setNodeMarkup(target, undefined, { ...node.attrs, [key]: slots(node.attrs) }),
      );
      return true;
    });
  }

  #exitStory(kind: StoryKind, slot: StorySlot, json: JSONContent[], dirty: boolean): void {
    this.#hideHeaderFooterContextTab();
    this.#stage?.setStoryEdit(null);
    this.#storyKind = null;
    if (dirty) this.#persistStory(kind, slot, json, this.#storyPage);
    this.#storyPage = -1;
    this.#storySection = -1;
    // Back to the body's issues (the persist above re-laid the doc first).
    this.#spelling.run();
  }

  /** Write a slots group through a transaction: the group lives on the
   *  current section's sectPr paragraph when there is one, else on the doc
   *  node (the #loadDoc state-rebuild path — the doc node is not step
   *  addressable; see #persistStory). */
  #writeSlots(key: "sectionHeaders" | "sectionFooters", group: Record<string, unknown>): void {
    const bridge = this.#bridge;
    const editor = this.editor;
    if (!bridge || !editor) return;
    const { doc, tr } = editor.state;
    const targetPos = this.#sections.sectionSectPrPos();
    if (targetPos != null) {
      const node = doc.nodeAt(targetPos);
      if (node) {
        tr.setNodeMarkup(targetPos, undefined, { ...node.attrs, [key]: group });
        editor.view.dispatch(tr);
        return;
      }
    }
    editor.view.dispatch(editor.state.tr.setDocAttribute(key, group));
  }

  /** Remove Header / Remove Footer — drop the story's whole slots group from
   *  the current section (Word removes the content; the slot stops
   *  rendering on every page). */
  #removeStory(kind: StoryKind): void {
    this.#writeSlots(this.#slotsKeyOf(kind), {});
  }

  /** Is this inline passthrough atom a PAGE (not NUMPAGES/PAGEREF) field? */
  static isPageField(child: JSONContent): boolean {
    if (child.type !== "inlinePassthrough") return false;
    try {
      const data = JSON.parse(String((child.attrs as { data?: string } | undefined)?.data)) as {
        simpleField?: { instruction?: string };
      };
      const instr = data.simpleField?.instruction?.trim().toUpperCase() ?? "";
      return instr.startsWith("PAGE") && !instr.startsWith("PAGES") && !instr.startsWith("PAGEREF");
    } catch {
      return false;
    }
  }

  /** The slots group as #writeSlots addresses it (same container semantics:
   *  the current section's sectPr paragraph, else the doc node). */
  #readSlotsGroup(key: "sectionHeaders" | "sectionFooters"): Record<string, unknown> {
    const editor = this.editor;
    if (!editor) return {};
    const targetPos = this.#sections.sectionSectPrPos();
    const group = (attrs: Record<string, unknown> | undefined): Record<string, unknown> =>
      (attrs?.[key] as Record<string, unknown> | undefined) ?? {};
    if (targetPos != null) {
      const node = editor.state.doc.nodeAt(targetPos);
      if (node) return group(node.attrs as Record<string, unknown>);
    }
    return group(editor.state.doc.attrs as Record<string, unknown>);
  }

  /** Remove Page Numbers — strip the PAGE field atoms from every slot of
   *  both stories (Word deletes the fields, leaving their paragraphs). */
  #removePageNumbers(): void {
    const strip = (blocks: unknown): unknown => {
      const json = blocks as JSONContent[] | undefined;
      if (!Array.isArray(json)) return blocks;
      return json.map((block) =>
        block.type === "paragraph"
          ? {
              ...block,
              content: (block.content ?? []).filter((c) => !DocenDocument.isPageField(c)),
            }
          : block,
      );
    };
    for (const key of ["sectionHeaders", "sectionFooters"] as const) {
      const group = this.#readSlotsGroup(key);
      const next: Record<string, unknown> = {};
      for (const slot of ["default", "first", "even", "odd"] as const) {
        if (group[slot] !== undefined) next[slot] = strip(group[slot]);
      }
      if (group.partNames !== undefined) next.partNames = group.partNames;
      this.#writeSlots(key, next);
    }
  }

  /** Word's furniture overflow rule: a header taller than the top margin
   *  pushes the body down, a taller footer pushes it up — each page by its
   *  own slot's LAID stack (the first page by the first slot when titlePage
   *  asks for one, even pages by the even slot). Slots without their own
   *  content fall back to the default stack (OOXML reference semantics),
   *  matching the stage's paint fallback — the heights are the same layout
   *  pass the painter's bands come from. */
  #pageInsets(
    flow: ProjectedFlowBox,
    furniture: ProjectedPageFurniture | undefined,
    laid: LaidFurnitureSection | undefined,
  ): FlowPageInsets | undefined {
    if (!furniture) return undefined;
    const topMargin = flow.contentTopPx;
    const bottomMargin = flow.pageHeightPx - flow.contentTopPx - flow.contentHeightPx;
    const headerDistance = furniture.headerDistancePx ?? 48;
    const footerDistance = furniture.footerDistancePx ?? 48;
    const height = (kind: "header" | "footer", slot: 0 | 1 | 2 | 3): number | undefined =>
      laid?.[kind][slot]?.heightPx;
    const inset = (headerPx: number | undefined, footerPx: number | undefined) => {
      const top = Math.max(0, headerDistance + (headerPx ?? 0) - topMargin);
      const bottom = Math.max(0, footerDistance + (footerPx ?? 0) - bottomMargin);
      return top > 0 || bottom > 0
        ? { topPx: Math.round(top), bottomPx: Math.round(bottom) }
        : undefined;
    };
    const out: FlowPageInsets = {};
    const defaultInset = inset(height("header", 0), height("footer", 0));
    if (defaultInset) out.default = defaultInset;
    if (furniture.titlePage) {
      const firstHeader = height("header", 1) ?? height("header", 0);
      const firstFooter = height("footer", 1) ?? height("footer", 0);
      const first = inset(firstHeader, firstFooter);
      if (first) out.first = first;
    }
    if (furniture.evenAndOddHeaders) {
      const even = inset(
        height("header", 2) ?? height("header", 0),
        height("footer", 2) ?? height("footer", 0),
      );
      if (even) out.even = even;
      if (furniture.oddHeader !== undefined || furniture.oddFooter !== undefined) {
        const odd = inset(
          height("header", 3) ?? height("header", 0),
          height("footer", 3) ?? height("footer", 0),
        );
        if (odd) out.odd = odd;
      }
    }
    return Object.keys(out).length > 0 ? out : undefined;
  }

  /** The PM node position of a drawing hit's target — the host paragraph's
   *  inner position via the caret map, then the index-th node of the hit's
   *  kind ("drawing" counts floating pictures + wps shapes + wpg groups,
   *  "inline" the non-floating images; a childPath targets a group member
   *  only while the group is entered). The resolution itself lives in the
   *  drawing domain (drawing/docx.ts). */
  #drawingNodePos(
    para: unknown,
    index: number,
    kind: "drawing" | "inline",
    childPath?: readonly number[],
    enterGroup?: boolean,
  ): number | null {
    const bridge = this.#bridge;
    if (!bridge) return null;
    return drawingNodePos(
      {
        doc: bridge.editor.state.doc,
        selection: bridge.editor.state.selection,
        posOfPara: (p) => bridge.posOfPara(p),
      },
      para,
      index,
      kind,
      childPath,
      enterGroup,
    );
  }

  /** The selected drawing's geometry in the dialog's display unit (cm for
   *  size and offsets, degrees for rotation) — an image sizes in px attrs
   *  while a shape/group payload sizes in EMU; null on any other selection. */
  #drawingStateOf(): DrawingPropertiesState | null {
    const sel = this.#activeEditor()?.state.selection;
    if (!(sel instanceof NodeSelection)) return null;
    const attrs = sel.node.attrs as Record<string, unknown>;
    // A shape/group carries its payload (floating + transformation) under
    // wpsShape/wpgGroup; an image carries floating flat and sizes in px.
    const payload = (attrs.wpsShape ?? attrs.wpgGroup) as
      | Record<string, unknown>
      | null
      | undefined;
    const floating = (payload ? payload.floating : attrs.floating) as Record<
      string,
      unknown
    > | null;
    if (!floating) return null;
    const sizeDiv = payload ? EMU_PER_CM : PX_PER_CM;
    const t = (payload?.transformation ?? {}) as Record<string, unknown>;
    const num = (v: unknown): number => (typeof v === "number" && Number.isFinite(v) ? v : 0);
    const cm = (v: number): number => Math.round((v / sizeDiv) * 100) / 100;
    const offsetCm = (v: unknown): number => Math.round((num(v) / EMU_PER_CM) * 100) / 100;
    const hPos = floating.horizontalPosition as Record<string, unknown> | undefined;
    const vPos = floating.verticalPosition as Record<string, unknown> | undefined;
    const margins = floating.margins as Record<string, unknown> | undefined;
    return {
      widthCm: cm(payload ? num(t.width) : num(attrs.width)),
      heightCm: cm(payload ? num(t.height) : num(attrs.height)),
      rotationDeg: num(payload ? t.rotation : attrs.rotation),
      offsetHCm: offsetCm(hPos?.offset),
      offsetVCm: offsetCm(vPos?.offset),
      relativeH: typeof hPos?.relative === "string" ? hPos.relative : "column",
      relativeV: typeof vPos?.relative === "string" ? vPos.relative : "paragraph",
      allowOverlap: floating.allowOverlap === true,
      layoutInCell: floating.layoutInCell !== false,
      lockAnchor: floating.lockAnchor === true,
      distanceCm: {
        top: offsetCm(margins?.top),
        bottom: offsetCm(margins?.bottom),
        left: offsetCm(margins?.left),
        right: offsetCm(margins?.right),
      },
      altText: typeof attrs.title === "string" ? attrs.title : "",
    };
  }

  /** The selected node when it's a source-carrying image (crop's target) —
   *  null for shapes and every other selection. */
  #selectedImage(): { src: string } | null {
    const sel = this.#activeEditor()?.state.selection;
    if (!(sel instanceof NodeSelection) || sel.node.type.name !== "image") return null;
    const src = sel.node.attrs.src;
    return typeof src === "string" && src ? { src } : null;
  }

  /** Whether the selected image actually carries an a:srcRect crop (Reset
   *  Crop's enable — resetting an uncropped picture is a no-op). */
  #selectedImageHasCrop(): boolean {
    const sel = this.#activeEditor()?.state.selection;
    if (!(sel instanceof NodeSelection) || sel.node.type.name !== "image") return false;
    return sel.node.attrs.crop != null;
  }

  /** The active view, normalized (an unknown attr value reads as print). */
  #viewMode(): "print" | "web" | "draft" | "read" {
    return this.view === "web" || this.view === "draft" || this.view === "read"
      ? this.view
      : "print";
  }

  /** Apply the `view` attribute: restage the render mode, re-project (the
   *  continuous views re-layout at the viewport width; Draft drops the
   *  furniture insets), trim the chrome in Read Mode, and sync the status
   *  bar. Word's Read Mode is read-only; the other views keep editability. */
  #applyView(): void {
    const mode = this.#viewMode();
    this.#stage?.setViewMode(mode);
    this.#syncReadChrome(mode === "read");
    this.#syncEditable();
    this.#renderDoc(this.getJSON());
    this.#updateStatus();
  }

  /** The one editable computation: host attr ∧ view mode ∧ document
   *  protection. Every path that derives editability from state calls this —
   *  protection changes just flip #docProtected and re-run it. */
  #syncEditable(): void {
    if (!this.editor) return;
    const editable =
      this.editable !== "false" && this.#viewMode() !== "read" && !this.#docProtected;
    if (
      this.editor.isEditable !== editable ||
      this.#bridge?.activeEditor().isEditable !== editable
    ) {
      this.#bridge?.setEditable(editable);
      this.#syncEditModeMenu();
    }
  }

  /** Read Mode trims the chrome to the document (Word hides the ribbon and
   *  most of the tab row). */
  #syncReadChrome(read: boolean): void {
    const ribbon = this.shadowRoot?.querySelector("docen-ribbon");
    if (ribbon) ribbon.toggleAttribute("hidden", read);
  }

  /** The canvas pipeline's projection half, shared by every layout path:
   *  compile → project (one section per document section) → lay each
   *  section's furniture ONCE (the insets and the painter's bands share the
   *  pass) → assemble the flow inputs. Pure preparation — no pagination. */
  #projectFlowSections(doc: JSONContent): ProjectedFlowInputs {
    const { sections, background } = projectDocument(
      compileDocument(this.#mergedView(doc)),
      // Word's Display for Review: "simple" is also the all-marks projection
      // minus the review chrome Word draws outside the flow, so only an
      // actual filter needs the non-default pass.
      this.#markupView !== "simple" || this.#markupAuthors
        ? { view: this.#markupView, authors: this.#markupAuthors ?? undefined }
        : undefined,
      // Alt+F9: every field projects its instruction instead of the result.
      this.#fieldCodes,
    );
    const stageSections: (ProjectedSection & CanvasStageSection)[] = sections.map((section) => ({
      ...section,
    }));
    // The continuous views (Web Layout / Read Mode) re-box every section to
    // the viewport width and lay it as ONE unbounded page — Word's web view
    // has no page breaks, and its text width follows the window (page margins
    // kept as the gutters). Furniture is a print concept: no insets. Columns
    // stay a print-layout feature in this pass.
    const mode = this.#viewMode();
    const continuous = mode === "web" || mode === "read";
    if (continuous) {
      // The scroll surface's width (the document area — the stage host is
      // width:fit-content and only reports the pages' own width) minus the
      // page gutter on each side.
      const area = this.shadowRoot?.querySelector<HTMLElement>("docen-document-area");
      const availW = Math.max(320, (area?.clientWidth ?? 794) - 48);
      for (const section of stageSections) {
        // Columns stay a print-layout feature: drop them at the source so
        // every downstream consumer (flow opts, separator painting) lays a
        // single-column stream.
        section.columns = undefined;
        const marginL = section.flow.contentLeftPx;
        const marginR =
          section.flow.pageWidthPx - section.flow.contentLeftPx - section.flow.contentWidthPx;
        section.flow = {
          ...section.flow,
          pageWidthPx: availW,
          contentWidthPx: Math.max(200, availW - marginL - marginR),
        };
      }
    }
    const laidFurniture = layFurnitureSections(stageSections, browserFontMetrics);
    stageSections.forEach((section, i) => {
      section.furnitureLaid = laidFurniture[i];
    });
    const flowSections = stageSections.map((section) => {
      const pageInsets = continuous
        ? undefined
        : this.#pageInsets(section.flow, section.furniture, section.furnitureLaid);
      return {
        blocks: section.blocks,
        // Continuous section breaks flow on (Word's Section Break Continuous)
        // instead of opening a fresh page.
        ...(section.type === "continuous" ? { type: section.type } : {}),
        opts: {
          ...section.flow,
          columns: section.columns,
          footnoteDefinitions: section.footnoteDefinitions,
          endnoteDefinitions: section.endnoteDefinitions,
          ...(continuous ? { unbounded: true, contentHeightPx: 1_000_000 } : {}),
          ...(pageInsets ? { pageInsets } : {}),
        },
      };
    });
    return { sections: stageSections, background, flowSections, viewMode: mode, continuous };
  }

  #refreshFurniture(projected: ProjectedFlowInputs): void {
    const laidFurniture = layFurnitureSections(projected.sections, browserFontMetrics);
    projected.sections.forEach((section, index) => {
      section.furnitureLaid = laidFurniture[index];
    });
    projected.flowSections = projected.flowSections.map((flowSection, index) => {
      const section = projected.sections[index]!;
      return {
        ...flowSection,
        opts: {
          ...flowSection.opts,
          pageInsets: projected.continuous
            ? undefined
            : this.#pageInsets(section.flow, section.furniture, section.furnitureLaid),
        },
      };
    });
  }

  /** The layout half in one synchronous drain — the pagination walk over the
   *  projected flow inputs, plus the continuous views' page-height correction
   *  (the unbounded layout reports where the content ends; the host sizes the
   *  page from it). */
  #laySections(projected: ProjectedFlowInputs): {
    pages: FlowPage[];
    sectionOfPage: number[];
  } {
    const { pages, sectionOfPage } = layoutFlowSections(projected.flowSections, this.#measurer);
    if (projected.continuous) {
      // Size each continuous page to where its content actually ends plus the
      // bottom margin.
      pages.forEach((page, i) => {
        const section = projected.sections[sectionOfPage[i] ?? 0];
        if (!section || page.contentBottomPx == null) return;
        const flow = section.flow;
        const bottomMargin = flow.pageHeightPx - flow.contentTopPx - flow.contentHeightPx;
        flow.pageHeightPx = Math.max(
          flow.pageHeightPx,
          Math.ceil(page.contentBottomPx) + flow.contentTopPx + bottomMargin,
        );
      });
    }
    return { pages, sectionOfPage };
  }

  /** The canvas pipeline's projection + layout half, shared by the full
   *  render and the story's live re-render. */
  #projectAndLayout(doc: JSONContent): {
    pages: FlowPage[];
    sectionOfPage: number[];
    sections: (ProjectedSection & CanvasStageSection)[];
    background?: ProjectedPageBackground;
  } {
    const projected = this.#projectFlowSections(doc);
    const resolved = this.#resolveFields(projected, this.#laySections(projected), doc);
    return {
      pages: resolved.pages,
      sectionOfPage: resolved.sectionOfPage,
      sections: projected.sections,
      background: projected.background,
    };
  }

  /** The per-render field context base: one fixed clock for the whole render
   *  (DATE/TIME stay stable while a single layout settles) plus the document
   *  state the evaluators read — core properties, filename, revision, custom
   *  properties. Word/char counts are edit-time values (NUMWORDS/NUMCHARS are
   *  not live fields), so the render base skips their text walk. */
  #renderFieldBase(doc: JSONContent): Omit<FieldContext, "frame" | "sequences"> {
    const attrs = (doc.attrs ?? {}) as {
      core?: Record<string, unknown>;
      documentExtras?: Record<string, unknown>;
    };
    const core = attrs.core ?? {};
    const revision = finiteNumber(core.revision);
    const custom = customPropertiesOf(attrs.documentExtras);
    return {
      now: new Date(),
      core,
      ...(this.filename != null && this.filename !== "" ? { filename: this.filename } : {}),
      ...(revision != null ? { revision } : {}),
      ...(custom ? { customProperties: custom } : {}),
    };
  }

  /** The pagination-feedback loop: resolve the live numbering fields against
   *  the pages just laid, and re-lay when a resolution rewrote measured text
   *  (the resolved value changes where a field breaks). Bounded by
   *  {@link FIELD_RESOLVE_PASSES}; returns the final pages plus the pages
   *  whose painted field values changed (the incremental path repaints just
   *  those). In field-code view (Alt+F9) the resolver resolves nothing, so
   *  code atoms stay untouched and no re-layout rides the toggle. */
  #resolveFields(
    projected: ProjectedFlowInputs,
    laid: { pages: FlowPage[]; sectionOfPage: number[] },
    doc: JSONContent,
  ): { pages: FlowPage[]; sectionOfPage: number[]; dirty?: number[] } {
    const styles = (doc.attrs as { styles?: StylesOptions }).styles;
    return resolvePageFieldsBounded(
      laid.pages,
      projected.sections,
      laid.sectionOfPage,
      liveFieldResolver(this.#renderFieldBase(doc), this.#fieldCodes),
      () => {
        this.#refreshFurniture(projected);
        return this.#laySections(projected);
      },
      FIELD_RESOLVE_PASSES,
      styleRefAliasesOf(styles),
    );
  }

  /** The pagination's view of a document position — the FieldFrame the field
   *  evaluators read (shown page number, page count, section number/span, the
   *  section's numFmt). Undefined before the first layout or when the caret
   *  map has no page for the position. */
  #fieldFrame(pos: number): FieldFrame | undefined {
    const pageIndex = this.#bridge?.pageOf(pos);
    if (pageIndex == null || pageIndex < 0 || pageIndex >= this.#pages.length) return undefined;
    const sections = this.#lastRun?.sections ?? [];
    const section = this.#sectionOfPage[pageIndex] ?? 0;
    const offsets = computePageNumberOffsets(sections, this.#sectionOfPage);
    const sectionPages = this.#sectionOfPage.reduce((n, s) => (s === section ? n + 1 : n), 0);
    const format = sections[section]?.pageNumbering?.format;
    return {
      page: pageIndex + 1 + (offsets[section] ?? 0),
      pageCount: this.#pages.length,
      section: section + 1,
      sectionPages,
      ...(format ? { pageFormat: format } : {}),
    };
  }

  /** Alt+F9 — Word's field-code display: every field projects its instruction
   *  text instead of its cached result until toggled back. */
  toggleFieldCodes(): void {
    this.#fieldCodes = !this.#fieldCodes;
    this.#renderDoc(this.getJSON());
  }

  /** The page→section origin resolver the bridge's caret maps need (each
   *  page's own section's content-box origin). */
  #pageOriginOf(
    sections: readonly (ProjectedSection & CanvasStageSection)[],
    sectionOfPage: readonly number[],
  ): (page: number) => { contentLeftPx: number; contentTopPx: number } {
    return (page) =>
      sections[sectionOfPage[page] ?? 0]?.flow ?? { contentLeftPx: 0, contentTopPx: 0 };
  }

  /** The canvas pipeline — the single render entry the bridge's transactions
   *  and the loaders share: compile → project → layout → paint, then re-arm
   *  the caret map against the fresh geometry. Page-level diff: only pages
   *  whose laid-out content changed repaint (the rest keep their canvas), so
   *  a keystroke costs one page, not one per scrolled-into-view page. */
  #renderDoc(doc: JSONContent): void {
    if (!this.#stageHost) return;
    const seq = ++this.#renderSeq;
    const projected = this.#projectFlowSections(doc);
    // A first render in a paged view (the open path) paints page-by-page:
    // the layout walk yields sealed pages, the stage appends their slots per
    // time slice, and the veil lifts over the first slice — an open shows its
    // first screens in seconds instead of blocking until the last page is
    // laid. Any render landing mid-walk (a transaction, a view switch) bumps
    // the sequence; the walk drops and this entry re-runs from the top.
    if (!this.#lastRun && !projected.continuous) {
      void this.#renderDocIncremental(projected, seq, doc);
      return;
    }
    const laid = this.#resolveFields(projected, this.#laySections(projected), doc);
    const run = {
      pages: laid.pages,
      sectionOfPage: laid.sectionOfPage,
      sections: projected.sections,
      background: projected.background,
      viewMode: projected.viewMode,
    };
    const prev = this.#lastRun;
    this.#lastRun = run;
    this.#pages = run.pages;
    this.#sectionOfPage = run.sectionOfPage;
    this.#flow = run.sections[0]?.flow;
    const stage = this.#armStage(run);
    // Anything structural (section geometry, page background, section count)
    // repaints everything — the per-page diff only skips pages whose
    // placement, section, AND background are all unchanged. A page-count
    // shift is deliberately NOT structural: deleting across a pagination
    // boundary bounces the count between renders, and a full repaint per
    // bounce is the visible flicker of holding Backspace. dirtyPagesOf
    // covers count changes positionally (pages past either end stay dirty;
    // the trailing slots' lifecycles are handled in sync). The overlapping
    // page range still compares its section map: a deletion may pull a later
    // section onto an existing page slot, which changes its flow/furniture.
    // Furniture compares on the projected options, not the laid stacks (the
    // stacks derive from them plus the already-compared flow width); the
    // frame CSS (background/borders) re-stamps on every sync and needs no
    // diff.
    const structural =
      !prev ||
      prev.viewMode !== run.viewMode ||
      prev.sectionOfPage.some(
        (section, index) =>
          index < run.sectionOfPage.length && section !== run.sectionOfPage[index],
      ) ||
      prev.background?.color !== run.background?.color ||
      prev.background?.image !== run.background?.image ||
      prev.sections.length !== run.sections.length ||
      prev.sections.some((s, i) => !deepEq(s.flow, run.sections[i]!.flow)) ||
      prev.sections.some((s, i) => !deepEq(s.furniture, run.sections[i]!.furniture)) ||
      prev.sections.some((s, i) => !deepEq(s.lineNumbers, run.sections[i]!.lineNumbers)) ||
      prev.sections.some((s, i) => !deepEq(s.pageNumbering, run.sections[i]!.pageNumbering)) ||
      prev.sections.some((s, i) => !deepEq(s.columns, run.sections[i]!.columns));
    const dirty = structural ? undefined : dirtyPagesOf(prev.pages, run.pages);
    stage.sync(run.pages, run.sections, run.sectionOfPage, run.background, dirty);
    this.#bridge?.updatePages(run.pages, this.#pageOriginOf(run.sections, run.sectionOfPage));
    this.#afterLayout();
  }

  /** The paged first render: consume {@link layoutSectionsIncremental} in
   *  ~12ms slices, syncing the stage's growing page list each slice (painted
   *  pages keep their canvas — only the slice's tail is dirty). The first
   *  slice lifts the opening veil and hands the painted pages a caret map;
   *  the finished walk records the run and arms the panes without a second
   *  sync. A render starting mid-walk bumps the sequence and this walk just
   *  drops — that render re-projects and takes over. */
  async #renderDocIncremental(
    projected: ProjectedFlowInputs,
    seq: number,
    doc: JSONContent,
  ): Promise<void> {
    const stage = this.#armStage(projected);
    const pages: FlowPage[] = [];
    const sectionOfPage: number[] = [];
    const origin = this.#pageOriginOf(projected.sections, sectionOfPage);
    const iterator = layoutSectionsIncremental(projected.flowSections, this.#measurer);
    let done = false;
    while (!done) {
      const painted = pages.length;
      const deadline = performance.now() + LAYOUT_SLICE_MS;
      let step = iterator.next();
      while (!step.done) {
        pages.push(step.value.page);
        sectionOfPage.push(step.value.section);
        if (performance.now() >= deadline) break;
        step = iterator.next();
      }
      if (step.done) done = true;
      // Another render started, or the element went away — the walk is dead.
      if (seq !== this.#renderSeq || !this.isConnected) return;
      stage.sync(
        pages,
        projected.sections,
        sectionOfPage,
        projected.background,
        Array.from({ length: painted }, () => false),
      );
      if (painted === 0) {
        // First slice: real pages are on screen — lift the veil and give the
        // painted range a caret map so clicks and typing already work.
        this.#setProgress();
        this.#bridge?.updatePages(pages, origin);
      }
      if (done) break;
      await new Promise((resolve) => requestAnimationFrame(() => resolve(null)));
    }
    // The whole page list is known now: resolve the live numbering fields
    // against it and repaint just the pages whose painted values changed. A
    // resolution that rewrote measured text (SECTION/SECTIONPAGES width)
    // re-lays synchronously — the pages array is then a fresh one.
    const resolved = this.#resolveFields(projected, { pages, sectionOfPage }, doc);
    if (seq !== this.#renderSeq || !this.isConnected) return;
    const finalPages = resolved.pages;
    const finalSectionOfPage = resolved.sectionOfPage;
    const finalOrigin = this.#pageOriginOf(projected.sections, finalSectionOfPage);
    if (finalPages !== pages) {
      stage.sync(finalPages, projected.sections, finalSectionOfPage, projected.background);
    } else if (resolved.dirty && resolved.dirty.length > 0) {
      const dirty = finalPages.map((_, index) => resolved.dirty!.includes(index));
      stage.sync(finalPages, projected.sections, finalSectionOfPage, projected.background, dirty);
    }
    this.#lastRun = {
      pages: finalPages,
      sectionOfPage: finalSectionOfPage,
      sections: projected.sections,
      background: projected.background,
      viewMode: projected.viewMode,
    };
    this.#pages = finalPages;
    this.#sectionOfPage = finalSectionOfPage;
    this.#bridge?.updatePages(finalPages, finalOrigin);
    this.#afterLayout();
  }

  /** Create the stage on first use and refresh its per-render context —
   *  idempotent setters both render paths call before their first sync. */
  #armStage(p: {
    sections: (ProjectedSection & CanvasStageSection)[];
    background?: ProjectedPageBackground;
    viewMode: "print" | "web" | "draft" | "read";
  }): CanvasStage {
    this.#stage ??= new CanvasStage(this.#stageHost!, {
      metrics: browserFontMetrics,
      sections: p.sections,
      sectionOfPage: [],
      background: p.background,
    });
    // A debug attribute stamped before the first render lands here.
    if (this.debug) this.#stage.setDebug(this.debug);
    this.#stage.setMarksLabels({
      pageBreak: t("marks.pageBreak", this),
      sectionBreak: t("marks.sectionBreak", this),
      sectionBreakContinuous: t("marks.sectionBreakContinuous", this),
      sectionBreakEvenPage: t("marks.sectionBreakEvenPage", this),
      sectionBreakOddPage: t("marks.sectionBreakOddPage", this),
    });
    // A `zoom` attribute parsed before the stage existed only recorded the
    // level here — push it in before the first sync sizes the slots. The
    // `show-marks` and `view` attributes get the same once-over (idempotent
    // setters; the read-only + chrome trimming rides #applyView's gate).
    if (this.#stage.zoom !== this.#zoom) this.#stage.setZoom(this.#zoom);
    if (this.hasAttribute("show-marks")) this.#stage.setShowMarks(true);
    if (this.#stage.viewMode !== p.viewMode) {
      this.#stage.setViewMode(p.viewMode);
      this.#syncReadChrome(p.viewMode === "read");
    }
    this.#syncEditable();
    return this.#stage;
  }

  /** The panes-and-status tail both render paths run after their final sync. */
  #afterLayout(): void {
    // w:updateFields (Options → Update fields on open): one Update All Fields
    // against the freshly pinned pagination. Deferred to this tail because the
    // command's REF/PAGEREF lookups read the bridge's page map, which the
    // just-finished render updated. It dispatches only when a cache changed —
    // no render loop.
    if (this.#updateFieldsOnOpen) {
      this.#updateFieldsOnOpen = false;
      this.#dialogs.updateAllFields();
    }
    this.#updateStatus();
    this.#comments.syncCommentsPane();
    this.#revisions.syncRevisionsPane();
    this.#spelling.schedule();
    this.#syncStatusLanguage();
  }

  /** The previous render's flow result — the diff base for the next one. */
  #lastRun?: {
    pages: FlowPage[];
    sectionOfPage: number[];
    sections: (ProjectedSection & CanvasStageSection)[];
    background?: ProjectedPageBackground;
    viewMode: "print" | "web" | "draft" | "read";
  };

  /** Bumped by every render — an incremental layout walk compares its capture
   *  against this each slice and drops when another render has started. */
  #renderSeq = 0;

  disconnectedCallback(): void {
    this.#bridge?.exitStory();
    this.#clipboard.hidePasteOptions();
    this.#langObserver?.disconnect();
    this.#unobserveLang?.();
    this.#unobserveLang = undefined;
    this.shadowRoot?.removeEventListener("command", this.#onCommand as EventListener);
    this.shadowRoot?.removeEventListener("item-context", this.#onItemContext as EventListener);
    this.shadowRoot?.removeEventListener("change", this.#onChange as EventListener);
    this.#fileInput?.removeEventListener("change", this.#onFileChange);
    this.#imageInput?.removeEventListener("change", this.#onImageChange);
    this.#pictureInput?.removeEventListener("change", this.#onPictureChange);
    this.shadowRoot
      ?.querySelector("docen-outline")
      ?.removeEventListener("outline:select", this.#navigation.onOutlineSelect as EventListener);
    this.removeEventListener("navigation:search", this.#navigation.onSearch as EventListener);
    this.removeEventListener("navigation:find", this.#navigation.onFind as EventListener);
    this.shadowRoot
      ?.querySelector(".search-results")
      ?.removeEventListener("click", this.#navigation.onSearchResultClick as EventListener);
    this.shadowRoot
      ?.querySelector("docen-find-replace-dialog")
      ?.removeEventListener("find-replace:action", this.#navigation.onFindReplace as EventListener);
    this.shadowRoot
      ?.querySelector("docen-options-dialog")
      ?.removeEventListener("options:ok", this.#onOptionsOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-note-settings-dialog")
      ?.removeEventListener("note-settings:ok", this.onNoteSettingsOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-line-numbers-dialog")
      ?.removeEventListener("line-numbers:ok", this.#sections.onLineNumbersOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-status-bar")
      ?.removeEventListener("language:open", this.#onLanguageOpen as EventListener);
    this.shadowRoot
      ?.querySelector("docen-language-dialog")
      ?.removeEventListener("language:ok", this.#dialogs.onLanguageOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-phonetic-dialog")
      ?.removeEventListener("phonetic:ok", this.#dialogs.onPhoneticOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-phonetic-dialog")
      ?.removeEventListener("phonetic:clear", this.#dialogs.onPhoneticClear as EventListener);
    this.shadowRoot
      ?.querySelector("docen-two-in-one-dialog")
      ?.removeEventListener("two-in-one:ok", this.#dialogs.onTwoInOneOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-define-list-dialog")
      ?.removeEventListener("define-list:ok", this.#dialogs.onDefineListOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-caption-dialog")
      ?.removeEventListener("caption:ok", this.#dialogs.onCaptionOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-note-dialog")
      ?.removeEventListener("note:ok", this.#dialogs.onNoteOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-field-dialog")
      ?.removeEventListener("field:ok", this.#dialogs.onFieldOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-chart-data-dialog")
      ?.removeEventListener("chart:ok", this.#dialogs.onChartOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-cross-reference-dialog")
      ?.removeEventListener("cross-ref:ok", this.#dialogs.onCrossRefOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-sources-dialog")
      ?.removeEventListener("sources:ok", this.#references.onSourcesOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-sources-dialog")
      ?.removeEventListener("citation:ok", this.#references.onCitationOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-recipients-dialog")
      ?.removeEventListener("recipients:ok", this.#merge.onRecipientsOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-merge-field-dialog")
      ?.removeEventListener("merge-field:ok", this.#onMergeFieldOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-symbol-dialog")
      ?.removeEventListener("symbol:insert", this.#onSymbolInsert as EventListener);
    this.shadowRoot
      ?.querySelector("docen-paragraph-dialog")
      ?.removeEventListener("paragraph:ok", this.#onParagraphDialogOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-paragraph-dialog")
      ?.removeEventListener("paragraph:default", this.#dialogs.onParagraphDefault as EventListener);
    this.shadowRoot
      ?.querySelector("docen-paste-special-dialog")
      ?.removeEventListener("paste-special:ok", this.#onPasteSpecialOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-font-dialog")
      ?.removeEventListener("font:ok", this.#onFontDialogOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-table-properties-dialog")
      ?.removeEventListener(
        "table-properties:ok",
        this.#dialogs.onTablePropertiesOk as EventListener,
      );
    this.shadowRoot
      ?.querySelector("docen-borders-shading-dialog")
      ?.removeEventListener(
        "borders-shading:ok",
        this.#sections.onBordersShadingOk as EventListener,
      );
    this.shadowRoot
      ?.querySelector("docen-watermark-dialog")
      ?.removeEventListener("watermark:ok", this.#design.onWatermarkOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-fill-effects-dialog")
      ?.removeEventListener("fill-effects:ok", this.#design.onFillEffectsOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-page-setup-dialog")
      ?.removeEventListener("page-setup:ok", this.#sections.onPageSetupOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-table-dialog")
      ?.removeEventListener("table-grid:insert", this.#onTableInsert as EventListener);
    this.shadowRoot
      ?.querySelector("docen-columns-dialog")
      ?.removeEventListener("columns:ok", this.#sections.onColumnsOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-link-dialog")
      ?.removeEventListener("link:ok", this.#onLinkOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-zoom-dialog")
      ?.removeEventListener("zoom:ok", this.#onZoomOk as EventListener);
    this.shadowRoot
      ?.querySelector("docen-status-bar")
      ?.removeEventListener("zoom:open", this.#onZoomOpen as EventListener);
    this.shadowRoot
      ?.querySelector("docen-status-bar")
      ?.removeEventListener("wordcount:open", this.#onWordCountOpen as EventListener);
    this.shadowRoot
      ?.querySelector<HTMLElement>("docen-status-bar")
      ?.removeEventListener("zoom:change", this.#onZoomChange as EventListener);
    this.shadowRoot
      ?.querySelector("docen-status-bar")
      ?.removeEventListener("view:select", this.#onViewSelect as EventListener);
    this.#stageHost?.removeEventListener("wheel", this.#onWheel as EventListener, {
      capture: true,
    });
    this.editor?.off("transaction", this.#onTransaction);
    this.editor?.off("selectionUpdate", this.#comments.syncActiveCommentCard);
    document.removeEventListener("fullscreenchange", this.#onFullscreenChange);
    this.removeEventListener("keydown", this.#onZoomKey);
    this.shadowRoot
      ?.querySelector("docen-ribbon")
      ?.removeEventListener("ribbon-mode-change", this.#onRibbonModeChange);
    this.#fontSyncCleanup?.();
    this.#fontSyncCleanup = undefined;
    clearTimeout(this.#autosaveTimer);
    this.#stopFormatPainter();
    this.#stopBorderPainting();
    this.#stopShapeDrawing();
    this.#navigation.dispose();
    this.#spelling.dispose();
    this.#bridge?.destroy();
    this.#bridge = undefined;
    this.#stage?.destroy();
    this.#stage = undefined;
    super.disconnectedCallback();
  }

  // ── Quick Access Toolbar (title bar) ──────────────────────────────────────

  /** The shown QAT ids, persisted across sessions; falls back to Word's
   *  default trio when nothing (or anything stale) is stored. */
  #qatIds(): string[] {
    try {
      const raw = localStorage.getItem(QAT_STORAGE_KEY);
      if (raw) {
        const ids = JSON.parse(raw) as unknown;
        if (
          Array.isArray(ids) &&
          ids.length > 0 &&
          ids.every((id) => QAT_CANDIDATES.some((c) => c.id === id))
        ) {
          return ids as string[];
        }
      }
    } catch {
      // Private mode / disabled storage — defaults only.
    }
    return [...QAT_DEFAULT];
  }

  #toggleQat(id: string): void {
    const cur = this.#qatIds();
    const next = cur.includes(id) ? cur.filter((x) => x !== id) : [...cur, id];
    try {
      localStorage.setItem(QAT_STORAGE_KEY, JSON.stringify(next));
    } catch {
      // Storage unavailable — the bar still toggles for this session.
    }
    // Re-stamp the header so the bar and the menu's checkmarks follow.
    this.#renderChrome();
  }

  // ── Auto-save (title bar switch) ──────────────────────────────────────────

  /** Debounces content changes into a localStorage backup while auto-save is
   *  on. The switch state and the backup are both per-filename so concurrent
   *  documents don't overwrite each other. */
  #autosaveTimer?: number;

  #autosaveEnabled(): boolean {
    try {
      return localStorage.getItem(AUTOSAVE_ON_KEY) === "1";
    } catch {
      return false;
    }
  }

  #setAutosave(on: boolean): void {
    try {
      localStorage.setItem(AUTOSAVE_ON_KEY, on ? "1" : "0");
      if (on) this.#scheduleAutosave();
      else {
        clearTimeout(this.#autosaveTimer);
        localStorage.removeItem(this.#autosaveKey());
      }
    } catch {
      // Storage unavailable — the switch still flips for this session.
    }
  }

  #autosaveKey(): string {
    return `docen:autosave:${this.getAttribute("filename") ?? "document"}`;
  }

  #scheduleAutosave(): void {
    if (!this.#autosaveEnabled() || !this.editor) return;
    clearTimeout(this.#autosaveTimer);
    this.#autosaveTimer = window.setTimeout(() => {
      try {
        const json = JSON.stringify(this.getJSON());
        if (json.length <= AUTOSAVE_MAX_CHARS) localStorage.setItem(this.#autosaveKey(), json);
      } catch {
        // Quota exceeded — keep the last good backup, retry on the next change.
      }
    }, 1500);
  }

  #renderHeader(): string {
    const user = this.getAttribute("user") ?? "";
    const avatar = this.getAttribute("avatar") ?? "";
    const filename = this.getAttribute("filename") ?? t("header.doc-name", this);
    const initial = user.trim().charAt(0).toUpperCase();
    const avatarMarkup = avatar
      ? `<img class="avatar avatar-img" src="${escapeHtml(avatar)}" alt="" />`
      : initial
        ? `<span class="avatar">${initial}</span>`
        : "";
    const autosave = t("header.autosave", this);
    const qatIds = this.#qatIds();
    // Undo/redo render as icon-only split buttons (Word's QAT shape): the
    // primary runs one step, the 14px caret opens the history flyout
    // (#fillHistory fills it on open). An empty stack hides the caret through
    // data-history-empty (documentStyles; Word shows no flyout for a fresh
    // document) — #updateStatus keeps the flag in step with the depths, the
    // header doesn't rebuild per transaction.
    const editorForDepth = this.#bridge?.activeEditor() ?? this.editor;
    const depthOf = (kind: "undo" | "redo"): number =>
      !editorForDepth
        ? 0
        : kind === "undo"
          ? undoDepth(editorForDepth.state)
          : redoDepth(editorForDepth.state);
    const qatButtons = QAT_CANDIDATES.filter((c) => qatIds.includes(c.id))
      .map((c) => {
        if (c.id === "undo" || c.id === "redo") {
          return `<docen-ribbon-split-button icon="${c.icon}" label="${t(c.labelKey, this)}" event="${c.id}" icon-only data-history="${c.id}" items="[]"${depthOf(c.id) === 0 ? " data-history-empty" : ""}></docen-ribbon-split-button>`;
        }
        return `<docen-ribbon-button icon="${c.icon}" label="${t(c.labelKey, this)}" event="${c.id}" icon-only></docen-ribbon-button>`;
      })
      .join("");
    const qatMenuItems = QAT_CANDIDATES.map((c) => {
      const on = qatIds.includes(c.id);
      // `checked` drives Fluent's checkmark glyph and the change event;
      // aria-checked is kept in sync by the element internals.
      return `<fluent-menu-item role="menuitemcheckbox" ${on ? "checked" : ""} data-qat="${c.id}">${t(c.labelKey, this)}</fluent-menu-item>`;
    }).join("");
    return `
          <div slot="start" style="display:flex;align-items:center;gap:4px">
            <span style="font-weight:600;font-size:13px;padding-inline:6px">${t("header.brand", this)}</span>
            <span class="autosave-label">${autosave}</span>
            <fluent-switch data-event="autosave" ${this.#autosaveEnabled() ? "checked" : ""} aria-label="${autosave}"></fluent-switch>
            ${qatButtons}
            <!-- The customize caret and the file menu detach from the QAT
                 cluster (the row's 4px gap would read the caret as the last
                 button's split dropdown, and butt it against the file name). -->
            <fluent-menu style="margin-inline-start:4px">
              <fluent-menu-button
                slot="trigger"
                appearance="subtle"
                icon-only
                class="qat-customize"
                title="${t("header.qat-customize", this)}"
              ></fluent-menu-button>
              <fluent-menu-list>${qatMenuItems}</fluent-menu-list>
            </fluent-menu>
            <fluent-menu style="margin-inline-start:10px">
              <fluent-menu-button
                slot="trigger"
                appearance="subtle"
                style="max-width:36vw;overflow:hidden;white-space:nowrap"
                title="${escapeHtml(filename)}"
              >${escapeHtml(filename)}</fluent-menu-button>
              <fluent-menu-list>
                <fluent-menu-item data-event="new">${t("header.new", this)}</fluent-menu-item>
                <fluent-divider role="separator" aria-orientation="horizontal" orientation="horizontal"></fluent-divider>
                <fluent-menu-item data-event="open">${t("header.open", this)}</fluent-menu-item>
                <fluent-divider role="separator" aria-orientation="horizontal" orientation="horizontal"></fluent-divider>
                <fluent-menu-item data-event="save-as">${t("header.save-as", this)}</fluent-menu-item>
                <fluent-menu-item data-event="save-as-markdown">${t("header.save-as-markdown", this)}</fluent-menu-item>
                <fluent-menu-item data-event="save-as-pdf">${t("header.save-as-pdf", this)}</fluent-menu-item>
                <fluent-divider role="separator" aria-orientation="horizontal" orientation="horizontal"></fluent-divider>
                <fluent-menu-item data-event="print">${t("header.print", this)}</fluent-menu-item>
                <fluent-divider role="separator" aria-orientation="horizontal" orientation="horizontal"></fluent-divider>
                <fluent-menu-item data-event="share">${t("header.share", this)}</fluent-menu-item>
                <fluent-divider role="separator" aria-orientation="horizontal" orientation="horizontal"></fluent-divider>
                <fluent-menu-item data-event="properties">${t("header.properties", this)}</fluent-menu-item>
                <fluent-menu-item data-event="inspect-document">${t("header.inspect", this)}</fluent-menu-item>
                <fluent-divider role="separator" aria-orientation="horizontal" orientation="horizontal"></fluent-divider>
                <fluent-menu-item data-event="options">${t("header.options", this)}</fluent-menu-item>
                <fluent-menu-item data-event="close">${t("header.close", this)}</fluent-menu-item>
              </fluent-menu-list>
            </fluent-menu>
          </div>
          <docen-command-search slot="search"></docen-command-search>
          <div slot="end" style="display:flex;align-items:center;gap:4px">
            <span style="display:inline-flex;align-items:center;gap:6px;padding-inline:6px">${avatarMarkup}${escapeHtml(user)}</span>
          </div>`;
  }

  /** Stamp the header + ribbon markup for the active locale (re-run on lang change). */
  #renderChrome(): void {
    const root = this.shadowRoot;
    // FAST fires @attr change callbacks during element upgrade, BEFORE the
    // template is stamped (connectedCallback runs after) — the shadowRoot
    // exists but is empty, so the title-bar query is null. Bail until stamped;
    // connectedCallback's explicit call does the first render.
    const titleBar = root?.querySelector("docen-title-bar");
    if (!root || !titleBar) return;
    const styles = this.editor?.state.doc.attrs?.styles ?? null;
    titleBar.innerHTML = this.#renderHeader();
    // Built-in tabs (Home/Insert/… with the live style gallery) come from
    // ribbonTabs; external add-ins layer their own tabs on top via
    // mergeRibbonSchema. The default add-in contributes no ribbon, so without
    // extra add-ins this is just the built-in set.
    const tabs = [
      ...ribbonTabs(styles, { revisionAuthors: this.#revisionAuthors() }),
      ...mergeRibbonSchema(this.addins),
    ];
    const ribbonEl = root.querySelector("docen-ribbon")!;
    // Pass the workspace as the i18n scope so labels resolve against
    // `<docen-workspace lang>` (forwarded from `<docen-document lang>`)
    // rather than `<html lang>`. `closest()` can't reach the workspace from
    // inside this fragment (shadow boundary + not yet inserted), so the
    // workspace element must be handed in explicitly.
    ribbonEl.replaceChildren(
      renderRibbonFromSchema(
        tabs,
        ribbonActions(),
        root.querySelector("docen-workspace") ?? document.documentElement,
      ),
    );
    // Feed the full ribbon schema (built-in tabs + addin contributions) to the
    // command search so it can flatten and index every command. Re-runs on
    // lang/addin change since #renderChrome is the single chrome re-stamp.
    const searchEl = root.querySelector("docen-command-search") as
      | (HTMLElement & { setTabs(tabs: readonly unknown[], scope: Element | null): void })
      | null;
    // Pass the workspace as the i18n scope so command labels resolve against
    // `<docen-workspace lang>` (forwarded from `<docen-document lang>`) — the
    // same scope the ribbon uses just above.
    searchEl?.setTabs(tabs, root.querySelector("docen-workspace"));
    this.#applyRibbonGreying();
    this.#syncEditModeMenu();
    this.#syncStoryMenus();
    this.#syncMarkupMenus();
    // The ribbon DOM was rebuilt from scratch — drop the stale context-tab
    // tracking, then re-append them if the selection is inside a table.
    this.#contextTabIds.clear();
    this.#syncContextTabs();
    this.#syncCellSize();
    this.#syncDrawingSize();
    this.#syncFormatButtons();
    this.#syncDrawingMenus();
    this.#renderPanes();
  }

  /** Fill a QAT history flyout with one entry per available step. PM's history
   *  keeps no per-item labels, so entries read "Edit N"; picking entry N
   *  arrives as the undo/redo command carrying its step count (#onCommand,
   *  Word's flyout shape). */
  #fillHistory(kind: "undo" | "redo"): void {
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    const split = this.shadowRoot?.querySelector(
      `docen-ribbon-split-button[data-history="${kind}"]`,
    );
    if (!editor || !split) return;
    const depth = kind === "undo" ? undoDepth(editor.state) : redoDepth(editor.state);
    const label = t("header.history-item", this);
    const items: Array<{ text: string; value: string }> = [];
    for (let steps = depth; steps >= 1; steps--) {
      items.push({ text: label.replace("{0}", String(steps)), value: String(steps) });
    }
    split.setAttribute("items", JSON.stringify(items));
  }

  /** Shadow-root click delegation for the history flyouts: the split's caret
   *  fills its item list as Fluent opens the drop-down (the primary's click is
   *  stopped inside the split, so only caret/menu clicks reach here). */
  readonly #onHistoryClick = (event: Event): void => {
    const split = (event.target as HTMLElement | null)?.closest?.(
      "docen-ribbon-split-button[data-history]",
    );
    if (split) {
      this.#fillHistory(split.getAttribute("data-history") as "undo" | "redo");
    }
  };

  /** Addin registry changed (add-in registered/removed) — re-stamp the ribbon
   *  so an external add-in's ribbon contribution appears. The default add-in
   *  contributes no ribbon, so this is a no-op for it; only extra add-ins add
   *  tabs. */
  protected addinsChanged(): void {
    this.#renderChrome();
  }

  /** Stamp pane titles + status text for the active locale (re-run on lang change). */
  #renderPanes(): void {
    const root = this.shadowRoot;
    if (!root) return;
    const navPane = root.querySelector('docen-task-pane[position="start"]');
    if (navPane) navPane.setAttribute("title", t("pane.navigation", this));
    const propsPane = root.querySelector('docen-task-pane[position="end"]');
    if (propsPane) propsPane.setAttribute("title", t("pane.properties", this));
    // The end-rail panes — the static template's title attrs are English
    // literals, so every pane's title is stamped here for the locale.
    for (const [part, key] of [
      ["comments-pane", "pane.comments"],
      ["revisions-pane", "pane.revisions"],
      ["clipboard-pane", "pane.clipboard"],
      ["proofing-pane", "pane.proofing"],
      ["styles-pane", "pane.styles"],
    ] as const) {
      root.querySelector(`docen-task-pane[part="${part}"]`)?.setAttribute("title", t(key, this));
    }
    // Status bar is dynamic (page count / caret page / zoom) — re-stamp it so a
    // locale change re-localizes the text too.
    this.#updateStatus();
  }

  /** Add-in ids currently registered from the `addins` attribute. Tracked so
   *  editing the attribute at runtime removes add-ins that fell out (addAddin
   *  alone is idempotent on add but can't detect a deletion). */
  #addinAttrIds = new Set<string>();

  /** Sync external add-ins with the `addins` JSON attribute: register new ids,
   *  remove ids no longer present. JSON can't carry functions, so only ribbon
   *  data contributions cross this boundary; command handlers stay in JS
   *  (addAddin with a full object). */
  #applyAddinsAttr(): void {
    const raw = this.getAttribute("addins");
    const next = new Set<string>();
    if (raw) {
      let parsed: unknown;
      try {
        parsed = JSON.parse(raw);
      } catch {
        return;
      }
      if (Array.isArray(parsed)) {
        for (const item of parsed) {
          if (
            item &&
            typeof item === "object" &&
            typeof (item as { id?: unknown }).id === "string"
          ) {
            const id = (item as { id: string }).id;
            next.add(id);
            if (!this.#addinAttrIds.has(id)) this.addAddin(item as DocenAddin<this>);
          }
        }
      }
    }
    // Remove add-ins that fell out of the attribute (covers editing it to drop
    // a tab at runtime, or removing the attribute entirely).
    for (const id of this.#addinAttrIds) {
      if (!next.has(id)) this.removeAddin(id);
    }
    this.#addinAttrIds = next;
  }

  /** Apply the `theme` attribute: switch the Fluent theme
   *  (light/dark/high-contrast/teams-*). */
  #applyThemeAttr(value: string): void {
    applyTheme(resolveTheme(value));
  }

  /** Grey out ribbon commands that have no handler (skeleton buttons). Runs
   *  after every ribbon re-stamp; fresh elements start un-disabled, so this is
   *  the single place `disabled` is applied. Only controls that support
   *  `disabled` (button/split-button/toggle-button) are greyed — combobox /
   *  color-picker lack it and live in wired tabs anyway. */
  #applyRibbonGreying(): void {
    const ribbon = this.shadowRoot?.querySelector("docen-ribbon");
    if (!ribbon) return;
    const wired = this.#wiredCommands();
    ribbon
      .querySelectorAll<HTMLElement>(
        "docen-ribbon-button[event], docen-ribbon-split-button[event], docen-ribbon-toggle-button[event], docen-ribbon-menu[event]",
      )
      .forEach((el) => {
        const event = el.getAttribute("event");
        if (!event) return;
        // A composite (split/menu) stays live while ANY drop-down variant
        // resolves to a wired command — greying the host would bury its live
        // items (the AutoFit split's face has no action, its three variants
        // do). A face-only split keeps its caret and opens the menu instead.
        const liveItems =
          el.tagName === "DOCEN-RIBBON-SPLIT-BUTTON" || el.tagName === "DOCEN-RIBBON-MENU"
            ? this.#ribbonMenuItems(el).some(
                (item) => !item.disabled && wired.has(item.event ?? event),
              )
            : false;
        if (wired.has(event) || liveItems) {
          el.removeAttribute("disabled");
          // A face with no action of its own opens the drop-down instead:
          // either its own event is unwired while the variants are live, or
          // the handler only exists for the variants' values (Columns).
          const faceOnly =
            el.tagName === "DOCEN-RIBBON-SPLIT-BUTTON" && FACE_ONLY_SPLITS.has(event);
          if (faceOnly || (liveItems && !wired.has(event)))
            el.setAttribute("primary-opens-menu", "");
          else el.removeAttribute("primary-opens-menu");
        } else {
          el.setAttribute("disabled", "");
          el.removeAttribute("primary-opens-menu");
        }
      });
    // The merge controls need a recipient data source (Word grays them the
    // same way until Select Recipients has run).
    const hasSource = this.#merge.recipients() !== null;
    for (const event of [
      "merge-field",
      "address-block",
      "greeting-line",
      "preview-results",
      "first-record",
      "last-record",
      "finish-merge",
    ]) {
      ribbon
        .querySelectorAll<HTMLElement>(`[event="${event}"]`)
        .forEach((el) => el.toggleAttribute("disabled", !hasSource));
    }
    // The ribbon DOM here is fresh (rebuilt or extended) — force the arrange
    // pass to re-read the selection instead of trusting the diff cache.
    this.#arrangeGrey = null;
    this.#syncArrangeGreying();
  }

  /** The previous arrange pass's selection class (floating "f" / inline "i"),
   *  so the per-transaction sync touches the DOM only on a change; null
   *  forces a re-run (a fresh ribbon DOM starts un-greyed). */
  #arrangeGrey: string | null = null;

  /** Word greys the Arrange group by selection: Align/z-order need a floating
   *  drawing, Wrap Text and Position also serve an inline drawing (they
   *  convert it), Rotate also an inline picture. The static pass can't see
   *  the selection, so this runs per transaction (and after every ribbon
   *  re-stamp). */
  #syncArrangeGreying(): void {
    const ribbon = this.shadowRoot?.querySelector("docen-ribbon");
    const editor = this.#activeEditor();
    if (!ribbon) return;
    if (!editor) {
      if (this.shadowRoot) syncCommandSearchAvailability(this.shadowRoot);
      return;
    }
    const state = editor.state;
    const floating = floatingDrawingAt(state) != null;
    const inlineImage = !floating && inlineImageAt(state) != null;
    const inlineDrawing = !floating && !inlineImage && inlineDrawingAt(state) != null;
    const key = `${floating ? "f" : ""}${inlineImage ? "i" : ""}${inlineDrawing ? "d" : ""}`;
    if (key === this.#arrangeGrey) {
      if (this.shadowRoot) syncCommandSearchAvailability(this.shadowRoot);
      return;
    }
    this.#arrangeGrey = key;
    for (const el of ribbon.querySelectorAll<HTMLElement>(
      "docen-ribbon-button[event], docen-ribbon-menu[event], docen-ribbon-split-button[event]",
    )) {
      const event = el.getAttribute("event") ?? "";
      const live = FLOATING_ONLY.has(event)
        ? floating
        : FLOATING_OR_INLINE.has(event)
          ? floating || inlineImage || inlineDrawing
          : FLOATING_OR_INLINE_IMAGE.has(event)
            ? floating || inlineImage
            : null;
      // Events outside the two sets keep the static pass's decision.
      if (live == null) continue;
      el.toggleAttribute("disabled", !live);
    }
    if (this.shadowRoot) syncCommandSearchAvailability(this.shadowRoot);
  }

  /** Re-stamp the Home tab's format toggles (Bold/Italic/…/alignment) against
   *  the caret/selection — Word's lit buttons. Runs per transaction after
   *  #syncArrangeGreying; toggleAttribute is a no-op on a same-value attr, so
   *  an unchanged state doesn't re-fire the component. `show-marks` is a
   *  chrome flag, not an editor state — the host attribute is its truth. */
  #syncFormatButtons(): void {
    const state = this.#activeEditor()?.state;
    if (!state) return;
    const rows: [string, boolean][] = [
      ...formatToggleStatesOf(state),
      ["show-marks", this.hasAttribute("show-marks")],
      // The format painter lights while armed (Word: the button stays lit
      // until the paint lands / sticky mode ends) — the host attribute is
      // its truth, same as show-marks.
      ["format-painter", this.hasAttribute("format-painter")],
      // Markdown input mode — the host flag is its truth (the Options
      // dialog writes it without a click, so the sync re-stamps both ways).
      ["markdown-input", this.#markdown],
    ];
    for (const [event, on] of rows) {
      for (const el of this.shadowRoot?.querySelectorAll<HTMLElement>(
        // A lit row may land on a plain toggle (bold) or on a split whose
        // primary carries the face ([pressed-face] guards the rest — underline
        // / bullet / ordered lists are the only opt-ins today).
        `docen-ribbon-toggle-button[event="${event}"], docen-ribbon-split-button[pressed-face][event="${event}"]`,
      ) ?? []) {
        el.toggleAttribute("pressed", on);
      }
    }
  }

  /** A composite control's parsed `items` attribute (menu variants), empty on
   *  malformed JSON so a typo greys the control rather than crashing. */
  #ribbonMenuItems(el: HTMLElement): {
    checked?: boolean;
    disabled?: boolean;
    event?: string;
    value?: string;
  }[] {
    try {
      return JSON.parse(el.getAttribute("items") ?? "[]") as {
        checked?: boolean;
        disabled?: boolean;
        event?: string;
        value?: string;
      }[];
    } catch {
      return [];
    }
  }

  /** Re-stamp the drawing state menus' checked rows against the selection —
   *  Wrap Text / Position (picture and shape tabs), Chart Type / Legend, and
   *  the shape Text Direction menu report the drawing's current mode (Word's
   *  checked gallery row). Runs per transaction after #syncContextTabs (the
   *  menus only exist while a drawing tab is stamped) — a same-value
   *  setAttribute fires no attr-changed callback, so an unchanged state
   *  doesn't re-render the menu. */
  #syncDrawingMenus(): void {
    const state = this.#activeEditor()?.state;
    if (!state) return;
    const chart = chartMenuValueOf(state);
    const rows: [event: string, value: string | null][] = [
      ["wrap", wrapMenuValueOf(state)],
      ["position", positionMenuValueOf(state)],
      ["chart-type", chart?.type ?? null],
      ["chart-legend", chart?.legend ?? null],
      ["shape-text-direction", textDirectionMenuValueOf(state)],
    ];
    for (const [event, value] of rows) {
      for (const el of this.shadowRoot?.querySelectorAll<HTMLElement>(
        `docen-ribbon-menu[event="${event}"]`,
      ) ?? []) {
        const items = this.#ribbonMenuItems(el).map((item) =>
          item.value == null ? item : { ...item, checked: item.value === value },
        );
        const json = JSON.stringify(items);
        if (json !== el.getAttribute("items")) el.setAttribute("items", json);
      }
    }
  }

  /** Re-stamp the tab-row "Editing" menu so its label + checked item match the
   *  editor's live editable state (initial render, after a switch, and on
   *  locale change — #renderChrome re-stamps the ribbon, so this runs after
   *  #applyRibbonGreying to override the static default items). */
  #syncEditModeMenu(): void {
    const menu = this.shadowRoot?.querySelector('docen-ribbon-menu[event="edit-mode"]');
    if (!menu) return;
    const editable = this.editor?.isEditable ?? true;
    menu.setAttribute("label", t(editable ? "ribbon.opt.editing" : "ribbon.opt.viewing", this));
    menu.setAttribute(
      "items",
      JSON.stringify([
        {
          text: t("ribbon.opt.editing", this),
          event: "edit-mode",
          value: "edit",
          checked: editable,
        },
        {
          text: t("ribbon.opt.viewing", this),
          event: "edit-mode",
          value: "view",
          checked: !editable,
        },
      ]),
    );
  }

  /** The document's revision authors (w:ins/@w:author, document order,
   *  deduped) — the Specific People menu's entries. */
  #revisionAuthors(): string[] {
    if (!this.editor) return [];
    const seen = new Set<string>();
    for (const r of collectRevisions(this.editor.state.doc)) {
      if (r.author !== "") seen.add(r.author);
    }
    return [...seen];
  }

  /** Re-stamp the Review → Tracking display controls so label + checked match
   *  the live Display for Review state (the #syncEditModeMenu pattern — runs
   *  on every chrome re-stamp, right after the greying pass). */
  #syncMarkupMenus(): void {
    const root = this.shadowRoot;
    const display = root?.querySelector('docen-ribbon-split-button[event="display-for-review"]');
    if (!display) return;
    const view = this.#markupView;
    const viewKey = {
      simple: "simple-marks",
      all: "all-marks",
      none: "no-marks",
      original: "original-marks",
    }[view];
    display.setAttribute("label", t(`ribbon.opt.${viewKey}`, this));
    display.setAttribute(
      "items",
      JSON.stringify(
        (
          [
            ["simple", "simple-marks"],
            ["all", "all-marks"],
            ["none", "no-marks"],
            ["original", "original-marks"],
          ] as const
        ).map(([value, key]) => ({
          text: t(`ribbon.opt.${key}`, this),
          event: "display-for-review",
          value,
          checked: value === view,
        })),
      ),
    );
    const authors = this.#revisionAuthors();
    const filtered = this.#markupAuthors;
    display
      .closest("docen-ribbon-group")
      ?.querySelector<HTMLElement>('docen-ribbon-menu[event="review-specific-people"]')
      ?.setAttribute(
        "items",
        JSON.stringify([
          {
            text: t("ribbon.opt.all-reviewers", this),
            event: "review-specific-people",
            value: "all",
            checked: filtered == null,
          },
          ...authors.map((a) => ({
            text: a,
            event: "review-specific-people",
            value: a,
            checked: filtered?.includes(a) ?? false,
          })),
        ]),
      );
  }

  /** Re-stamp the Header/Footer split drop-downs with live checked flags —
   *  the slot-visibility items read sectionProperties (titlePage /
   *  evenAndOddHeaders), which the static ribbon schema can't carry. Runs on
   *  every chrome re-stamp and every transaction (a flag toggle flips its
   *  check on the next pass). */
  #syncStoryMenus(): void {
    const attrs = this.editor?.state.doc.attrs as
      | {
          sectionProperties?: { titlePage?: boolean };
          documentExtras?: { settings?: { evenAndOddHeaders?: boolean } };
        }
      | undefined;
    // titlePage is a sectPr flag; evenAndOddHeaders lives in settings.xml
    // (toggled through documentExtras — see SectionsCommands.toggleSectionFlag).
    const sp = attrs?.sectionProperties;
    const oddEven = attrs?.documentExtras?.settings?.evenAndOddHeaders;
    const stamp = (kind: "header" | "footer"): void => {
      const el = this.shadowRoot?.querySelector(`docen-ribbon-split-button[event="${kind}"]`);
      if (!el) return;
      el.setAttribute(
        "items",
        JSON.stringify([
          {
            text: t(kind === "header" ? "ribbon.opt.edit-header" : "ribbon.opt.edit-footer", this),
            value: "edit",
          },
          {
            text: t(
              kind === "header" ? "ribbon.opt.remove-header" : "ribbon.opt.remove-footer",
              this,
            ),
            value: kind === "header" ? "remove-header" : "remove-footer",
          },
          {
            text: t("ribbon.opt.different-first", this),
            value: "title-page",
            checked: !!sp?.titlePage,
          },
          {
            text: t("ribbon.opt.odd-even", this),
            value: "odd-even",
            checked: !!oddEven,
          },
        ]),
      );
    };
    stamp("header");
    stamp("footer");
    // While a story is open the chrome re-stamp may have rebuilt the ribbon —
    // re-hang the context tab and mirror the flags into its checkboxes.
    if (this.#storyKind != null) {
      this.#showHeaderFooterContextTab();
      const titleCb = this.shadowRoot?.querySelector(
        'docen-ribbon-checkbox[event="header-option"][value="title-page"]',
      );
      titleCb?.toggleAttribute("checked", !!sp?.titlePage);
      const oddEvenCb = this.shadowRoot?.querySelector(
        'docen-ribbon-checkbox[event="header-option"][value="odd-even"]',
      );
      oddEvenCb?.toggleAttribute("checked", !!oddEven);
    }
  }

  /** Word's Header & Footer Tools — append the contextual tab while a story
   *  is open and activate it (Word drops you on the tab); idempotent across
   *  chrome re-stamps. */
  #showHeaderFooterContextTab(): void {
    const root = this.shadowRoot;
    const tablist = root?.querySelector("fluent-tablist");
    const ribbon = root?.querySelector("docen-ribbon");
    if (!root || !tablist || !ribbon) return;
    if (tablist.querySelector("#header-footer-tab")) return;
    const scope = root.querySelector("docen-workspace") ?? this;
    const built = buildContextualTab(headerFooterContextTab(), scope);
    tablist.append(built.tab);
    ribbon.append(built.panel);
    tablist.setAttribute("activeid", "header-footer-tab");
    this.#applyRibbonGreying();
  }

  #hideHeaderFooterContextTab(): void {
    const root = this.shadowRoot;
    const tablist = root?.querySelector("fluent-tablist");
    const ribbon = root?.querySelector("docen-ribbon");
    if (!root || !tablist || !ribbon) return;
    if (!tablist.querySelector("#header-footer-tab")) return;
    if (tablist.getAttribute("activeid") === "header-footer-tab")
      tablist.setAttribute("activeid", DEFAULT_RIBBON_TAB);
    tablist.querySelector("#header-footer-tab")?.remove();
    ribbon.querySelector('docen-ribbon-panel[value="header-footer-tab"]')?.remove();
    this.#applyRibbonGreying();
  }

  /** Mirror the caret cell's live width/height into the Cell Size combos —
   *  Word behavior: the boxes report the selection's column width and row
   *  height (in the locale's unit system), not a fixed default. Runs on every
   *  chrome re-stamp and transaction (via #setupFontSync). */
  #syncCellSize(): void {
    const root = this.shadowRoot;
    const widthEl = root?.querySelector('docen-ribbon-combobox[event="cell-width"]');
    const heightEl = root?.querySelector('docen-ribbon-combobox[event="cell-height"]');
    const editor = this.#activeEditor();
    if ((!widthEl && !heightEl) || !editor) return;
    const anchor = tableAncestry(editor.state);
    if (!anchor) return;
    const scope = root?.querySelector("docen-workspace") ?? this;
    const { $from } = editor.state.selection;
    if (widthEl) {
      const widths = ($from.node(anchor.tableAt).attrs as { columnWidths?: number[] | null })
        .columnWidths;
      const col = $from.index(anchor.rowAt);
      const tw = widths != null && col < widths.length ? widths[col] : undefined;
      widthEl.setAttribute("value", tw != null ? formatMeasureTwip(tw, scope) : "");
    }
    if (heightEl) {
      const h = ($from.node(anchor.rowAt).attrs as { height?: { value?: number } | null }).height;
      heightEl.setAttribute(
        "value",
        h?.value != null ? formatMeasureTwip(h.value, scope) : useCmUnits(scope) ? "自动" : "auto",
      );
    }
  }

  /** Mirror the selected drawing's live width/height into the Picture/Shape
   *  Format Size combos — Word behavior: the boxes report the selection's
   *  extent in the locale's unit system and follow every resize. Runs on
   *  every chrome re-stamp and transaction (via #setupFontSync). */
  #syncDrawingSize(): void {
    const root = this.shadowRoot;
    const widthEl = root?.querySelector('docen-ribbon-input[event="drawing-width"]');
    const heightEl = root?.querySelector('docen-ribbon-input[event="drawing-height"]');
    const editor = this.#activeEditor();
    if ((!widthEl && !heightEl) || !editor) return;
    const sel = editor.state.selection;
    if (!(sel instanceof NodeSelection)) return;
    const name = sel.node.type.name;
    const attrs = sel.node.attrs as Record<string, unknown>;
    // An image's extent lives in px attrs (15 tw to the px at 96 DPI); a
    // shape/group/chart's in its payload transformation EMU (635 to the tw).
    let pair: { w: unknown; h: unknown; tw: (v: number) => number } | null = null;
    if (name === "image") pair = { w: attrs.width, h: attrs.height, tw: (v) => v * 15 };
    else if (name === "wpsShape" || name === "wpgGroup" || name === "chart") {
      const t = (attrs[name] as Record<string, unknown> | undefined)?.transformation as
        | Record<string, unknown>
        | undefined;
      pair = { w: t?.width, h: t?.height, tw: (v) => v / 635 };
    }
    if (!pair) return;
    const scope = root?.querySelector("docen-workspace") ?? this;
    const show = (el: Element | null | undefined, v: unknown): void => {
      el?.setAttribute(
        "value",
        typeof v === "number" && v > 0 ? formatMeasureTwip(pair!.tw(v), scope) : "",
      );
    };
    show(widthEl, pair.w);
    show(heightEl, pair.h);
  }

  /** Contextual tab ids currently appended to the ribbon (Word's Table Tools).
   *  Non-empty ⇔ the selection is inside a table; #syncContextTabs diffs this
   *  against that fact so the per-transaction pass is a cheap equality check. */
  #contextTabIds = new Set<string>();

  /** Word's Table Tools + Equation Tools — append/remove the contextual tabs as
   *  the selection enters/leaves their owning context (a table, or a math
   *  atom). Runs per transaction (via #setupFontSync) and after every chrome
   *  re-stamp (#renderChrome, which clears the tracking set because the ribbon
   *  DOM was rebuilt). */
  #syncContextTabs(): void {
    const root = this.shadowRoot;
    const tablist = root?.querySelector("fluent-tablist");
    const ribbon = root?.querySelector("docen-ribbon");
    if (!root || !tablist || !ribbon) return;
    const scope = root.querySelector("docen-workspace") ?? this;
    // The tab ids the current selection calls for (a picture selection and a
    // math selection never coexist; a picture inside a table keeps both —
    // Word's Table Tools stay up with Picture Tools).
    const want = new Map<string, RibbonTab>();
    const editor = this.#activeEditor();
    if (editor) {
      const state = editor.state;
      const drawing = drawingSelectionKind(state);
      if (drawing === "picture") want.set("picture-format", pictureFormatTab());
      else if (drawing === "chart") want.set("chart-design", chartDesignTab());
      else if (drawing) want.set("shape-format", shapeFormatTab());
      if (tableAncestry(state)) for (const tab of tableContextTabs(scope)) want.set(tab.id, tab);
      else if (mathAtomAt(state)) want.set("equation", equationContextTab());
    }
    const present = this.#contextTabIds;
    const changed = want.size !== present.size || [...want.keys()].some((id) => !present.has(id));
    if (!changed) return;
    // Retire the tabs whose context the selection left (activeid first, so
    // the tablist never holds an id with no matching tab).
    const active = tablist.getAttribute("activeid") ?? "";
    if (present.has(active) && !want.has(active))
      tablist.setAttribute("activeid", DEFAULT_RIBBON_TAB);
    for (const id of present) {
      if (want.has(id)) continue;
      // A retiring panel's Fluent controls may be mid-teardown in their own
      // blur handlers (clicking away from a combobox detaches its popover,
      // then the selection transaction lands here) — the removal races that
      // cleanup, so a node lost along the way is fine. The tab goes last so
      // it still retires even when the panel's teardown throws.
      try {
        ribbon.querySelector(`docen-ribbon-panel[value="${id}"]`)?.remove();
      } catch {
        /* the blur handler already tore it down */
      }
      try {
        tablist.querySelector(`#${id}`)?.remove();
      } catch {
        /* the blur handler already tore it down */
      }
    }
    // Append the fresh arrivals and activate them (Word drops you on the tab).
    let firstNew: string | null = null;
    for (const [id, tab] of want) {
      if (present.has(id)) continue;
      const built = buildContextualTab(tab, scope);
      tablist.append(built.tab);
      ribbon.append(built.panel);
      firstNew = firstNew ?? id;
    }
    if (firstNew) tablist.setAttribute("activeid", firstNew);
    present.clear();
    for (const id of want.keys()) present.add(id);
    this.#applyRibbonGreying();
  }

  /** The full set of wired command names (Tiptap dispatch + locally handled +
   *  addin commands). External add-ins register non-Tiptap actions (e.g. open a
   *  URL) via `commands`; their keys count as wired so {@link #applyRibbonGreying}
   *  doesn't disable the controls that dispatch them. */
  #wiredCommands(): Set<string> {
    const wired = new Set<string>([...WIRED_DISPATCH, ...LOCAL_HANDLED]);
    for (const addin of this.addins) {
      if (!addin.commands) continue;
      for (const key of Object.keys(addin.commands)) wired.add(key);
    }
    return wired;
  }

  /** Dispatch a cancelable event; returns true when a host preventDefaulted it
   *  (i.e. took over the action). Lets save/open/print/new work out-of-box yet
   *  stay overridable. */
  #emitCancelable(
    name:
      | "docen:save"
      | "docen:save-as"
      | "docen:open"
      | "docen:new"
      | "docen:print"
      | "docen:close",
    detail?: { format?: "docx" | "markdown" | "pdf" },
  ): boolean {
    const event = new CustomEvent(name, {
      bubbles: true,
      composed: true,
      cancelable: true,
      detail,
    });
    this.dispatchEvent(event);
    return event.defaultPrevented;
  }

  /** docen:change — fired on every doc-changing transaction (autosave driver,
   *  mirroring OnlyOffice's onDocumentStateChange). Selection-only transactions
   *  are skipped. */
  readonly #onTransaction = (props: { transaction: Transaction }): void => {
    // The status-bar language mirrors the caret's proofing language (Word).
    if (props.transaction.selectionSet) this.#syncStatusLanguage();
    if (props.transaction.docChanged) {
      this.#jsonDirty = true;
      this.#spelling.mapThrough(props.transaction);
      this.dispatchEvent(
        new CustomEvent("docen:change", { bubbles: true, composed: true, detail: { dirty: true } }),
      );
      if (this.#autosaveEnabled()) this.#scheduleAutosave();
    }
  };

  /** Toggle a task pane open/closed (ribbon View → toggle-navigation). */
  #togglePane(id: TaskPaneId): void {
    this.#setTaskpane(id, !this.getTaskpaneState(id));
  }

  /** Parse the declarative `section-properties` / `styles` attributes (JSON).
   *  Lets a host bootstrap page setup + named styles without openDOCX/setJSON.
   *  Malformed JSON is ignored (warned) so a typo never breaks the editor. */
  #readInitAttrs(): {
    sectionProperties?: SectionPropertiesOptions;
    styles?: StylesOptions;
  } {
    const out: { sectionProperties?: SectionPropertiesOptions; styles?: StylesOptions } = {};
    const sp = this.getAttribute("section-properties");
    if (sp) {
      try {
        out.sectionProperties = JSON.parse(sp) as SectionPropertiesOptions;
      } catch {
        console.warn("[docen-document] invalid section-properties JSON — ignored");
      }
    }
    const st = this.getAttribute("styles");
    if (st) {
      try {
        out.styles = JSON.parse(st) as StylesOptions;
      } catch {
        console.warn("[docen-document] invalid styles JSON — ignored");
      }
    }
    return out;
  }

  /** Runtime `section-properties` change: deep-merge into the body section's
   *  sectPr (a default doc is single-section); the dispatched transaction
   *  re-renders the canvas with the new geometry. */
  #applySectionPropertiesAttr(): void {
    const editor = this.editor;
    if (!editor) return;
    const parsed = this.#readInitAttrs().sectionProperties;
    if (!parsed) return;
    const cur = (editor.state.doc.attrs as { sectionProperties?: SectionPropertiesOptions })
      .sectionProperties;
    editor.view.dispatch(
      editor.state.tr.setDocAttribute("sectionProperties", mergeSectionProperties(cur, parsed)),
    );
  }

  /** Runtime `styles` change: replace doc.attrs.styles (the style library
   *  re-renders through the layout pipeline and the Styles gallery). */
  #applyStylesAttr(): void {
    const editor = this.editor;
    if (!editor) return;
    const parsed = this.#readInitAttrs().styles;
    if (parsed === undefined) return;
    editor.view.dispatch(editor.state.tr.setDocAttribute("styles", parsed));
    this.#renderChrome();
  }

  /** Apply a zoom level (percent, clamped 10–500) to the page stage and
   *  refresh the status bar. The stage sizes its slots to the scaled page
   *  directly (no CSS zoom — bitmaps stay 1:1 with screen pixels at every
   *  level). Idempotent (no-op on no change) and dispatches
   *  `docen:zoom-change` on a real flip — so the host, status-bar slider, and
   *  external listeners stay in sync through one funnel (Office
   *  `Office.Document.zoom.set` equivalent). */
  #setZoom(pct: number): void {
    const next = Math.max(10, Math.min(500, Math.round(pct)));
    if (next === this.#zoom) return;
    this.#zoom = next;
    this.#stage?.setZoom(next);
    // The frames resized under the overlays — re-place them at the new scale.
    this.#bridge?.replaceOverlays();
    this.#updateStatus();
    this.dispatchEvent(
      new CustomEvent("docen:zoom-change", {
        bubbles: true,
        composed: true,
        detail: { zoom: this.#zoom },
      }),
    );
  }

  /** Resolve a zoom preset to a percent. Numeric presets map directly; the
   *  geometric ones read the stage viewport against the flow box (layout px
   *  at 100%) — page width fills the area width, text width fills it with the
   *  content column, one page fits the whole sheet into the visible height. */
  #zoomPreset(preset: string): void {
    if (/^\d+$/.test(preset)) return this.#setZoom(Number(preset));
    const area = this.shadowRoot?.querySelector("docen-document-area");
    const flow = this.#flow;
    if (!area || !flow) return;
    if (preset === "page-width") return this.#setZoom((area.clientWidth / flow.pageWidthPx) * 100);
    if (preset === "text-width")
      return this.#setZoom((area.clientWidth / flow.contentWidthPx) * 100);
    if (preset === "fit-page") {
      // Whole sheet visible: the net content-box height (clientHeight includes
      // the area's paddings, which would clip the page edges otherwise).
      const style = getComputedStyle(area);
      const visible =
        area.clientHeight -
        Number.parseFloat(style.paddingTop) -
        Number.parseFloat(style.paddingBottom);
      return this.#setZoom(
        Math.min(area.clientWidth / flow.pageWidthPx, visible / flow.pageHeightPx) * 100,
      );
    }
  }

  /** The Zoom dialog (View → Zoom, the status-bar percent click) — prefilled
   *  with the current zoom; the commit applies the preset or free percent. */
  #showZoomDialog(): void {
    (
      this.shadowRoot?.querySelector("docen-zoom-dialog") as { show(zoom: number): void } | null
    )?.show(this.#zoom);
  }

  readonly #onZoomOk = (event: CustomEvent<string | number>): void => {
    if (typeof event.detail === "number") this.#setZoom(event.detail);
    else this.#zoomPreset(event.detail);
  };

  readonly #onZoomOpen = (): void => {
    this.#showZoomDialog();
  };

  readonly #onWordCountOpen = (): void => {
    this.#showWordCount();
  };

  /** A status-bar view button (the detail names the status-bar's view:
   *  "reading" | "print" | "web") → the `view` attribute. */
  readonly #onViewSelect = (event: CustomEvent<{ view?: string }>): void => {
    const v = event.detail?.view;
    this.setAttribute("view", v === "reading" ? "read" : v === "web" ? "web" : "print");
  };

  /** Paste Special's pick — re-run the paste in that mode ("text" skips the
   *  rich legs, like the menu's Keep Text Only). */
  readonly #onPasteSpecialOk = (event: CustomEvent<"html" | "text">): void => {
    void this.#clipboard.paste(event.detail === "text");
  };

  /** Refresh the status bar to mirror Word's bottom row: the left cluster is
   *  the caret's section, then "Page X of Y", then the word count; the right
   *  cluster is the zoom slider value + percent. Runs on every transaction
   *  (caret moves, a re-render changes the page count) and on zoom / locale
   *  change. The word count is cached by doc nodeSize so caret moves skip
   *  re-walking the full document. */
  #updateStatus(): void {
    const root = this.shadowRoot;
    if (!root) return;
    const bar = root.querySelector<HTMLElement>("docen-status-bar");
    const editor = this.editor;
    const storyActive = this.#storyKind != null && this.#storyPage >= 0;
    const storyLocation = storyActive
      ? storyStatusLocation(this.#storyPage, this.#storySection)
      : null;
    const page = storyLocation
      ? storyLocation.page
      : editor
        ? (this.#bridge?.pageOf(editor.state.selection.from) ?? -1) + 1
        : 0;
    const total = this.#pages.length;
    // The caret's section: the section its page belongs to (1-based).
    const section = storyLocation
      ? storyLocation.section
      : page > 0
        ? (this.#sectionOfPage[page - 1] ?? 0) + 1
        : 1;
    // Word count is cached by doc nodeSize so caret moves skip re-walking the
    // full document (CharacterCount.words() regexes all text).
    const docSize = editor?.state.doc.nodeSize ?? 0;
    if (docSize !== this.#lastDocSize) {
      const cc = editor?.storage.characterCount as { words?: () => number } | undefined;
      this.#lastWords = cc?.words?.() ?? 0;
      this.#lastDocSize = docSize;
    }
    // Push the numeric state to <docen-status-bar>; it localizes + renders.
    if (bar) {
      bar.setAttribute("section", String(section));
      bar.setAttribute("page", String(page || 1));
      bar.setAttribute("total", String(total || 1));
      bar.setAttribute("words", String(this.#lastWords));
      bar.setAttribute("zoom", String(this.#zoom));
      bar.setAttribute("view", this.#viewMode());
    }
    // The QAT history carets follow the undo/redo depths live (the header
    // only rebuilds on chrome renders — Word hides the flyout on an empty
    // stack; documentStyles' [data-history-empty] rule drops the caret).
    const liveEditor = this.#bridge?.activeEditor() ?? editor;
    for (const [kind, depth] of [
      ["undo", liveEditor ? undoDepth(liveEditor.state) : 0],
      ["redo", liveEditor ? redoDepth(liveEditor.state) : 0],
    ] as const) {
      root
        .querySelector(`docen-ribbon-split-button[data-history="${kind}"]`)
        ?.toggleAttribute("data-history-empty", depth === 0);
    }
  }

  /** Word Count (Review tab) — compute the document statistics twice (Word's
   *  dialog shape): the body alone, and with textboxes + footnotes/endnotes
   *  folded back in — the dialog's "include" toggle (default ON) switches
   *  between the two readouts. Textboxes are wpsShape subtrees and textbox
   *  nodes in the body; the notes live in the documentExtras channels. */
  // ── Picture pixel tools (Picture Format → Adjust) ──

  /** The selected picture's attrs, or null when the selection isn't one. */
  #selectedPictureAttrs(): Record<string, unknown> | null {
    const editor = this.editor;
    if (!editor) return null;
    const sel = editor.state.selection;
    if (!(sel instanceof NodeSelection) || sel.node.type.name !== "image") return null;
    return sel.node.attrs as Record<string, unknown>;
  }

  #showCompressPictures(): void {
    const dialog = this.shadowRoot?.querySelector("docen-compress-pictures-dialog") as
      | (HTMLElement & { show(): void })
      | undefined;
    if (!this.#selectedPictureAttrs() || !dialog) return;
    dialog.show();
  }

  readonly #onCompressOk = (
    event: CustomEvent<{ ppi: number | null; dropCrop: boolean }>,
  ): void => {
    const editor = this.editor;
    const attrs = this.#selectedPictureAttrs();
    if (!editor || !attrs || typeof attrs.src !== "string") return;
    const { ppi, dropCrop } = event.detail ?? { ppi: 220, dropCrop: false };
    // The resample size is the display size at the target ppi (the frame
    // keeps its CSS size — only the pixel density changes); "keep current
    // resolution" re-encodes without resampling. Never upscales.
    const width = typeof attrs.width === "number" ? attrs.width : 400;
    const height = typeof attrs.height === "number" ? attrs.height : 300;
    const target =
      ppi == null ? { width, height } : { width: (width / 96) * ppi, height: (height / 96) * ppi };
    void compressPictureSrc(attrs.src, target, attrs.crop as CropRect | undefined, dropCrop)
      .then((src) => {
        editor.commands["picture-pixels"](JSON.stringify({ src, dropCrop }));
      })
      .catch(() => {
        /* a source that no longer decodes keeps the current one */
      });
  };

  /** Arm the canvas eyedropper: the next press on a picture re-encodes it
   *  with the sampled color cleared (Word's Set Transparent Color). */
  #armTransparentPick(): void {
    const bridge = this.#bridge;
    const editor = this.editor;
    if (!bridge || !editor) return;
    bridge.setTransparentPick((hit, nx, ny) => {
      const pos = this.#drawingNodePos(hit.para, hit.index, hit.kind, hit.childPath);
      if (pos == null) return;
      const node = editor.state.doc.nodeAt(pos);
      if (!node || node.type.name !== "image" || typeof node.attrs.src !== "string") return;
      void pickTransparentColor(
        node.attrs.src as string,
        nx,
        ny,
        node.attrs.crop as CropRect | undefined,
      )
        .then((src) => {
          // patchPicture re-checks the selection, so a press elsewhere in
          // between simply declines the swap.
          editor.commands["picture-pixels"](JSON.stringify({ src }));
        })
        .catch(() => {
          /* an undecodable source keeps the current pixels */
        });
    });
  }

  #showWordCount(): void {
    const editor = this.editor;
    const dialog = this.shadowRoot?.querySelector("docen-word-count-dialog") as
      | (HTMLElement & { stats?: string; statsExtra?: string; show(): void })
      | undefined;
    if (!editor || !dialog) return;
    // Walk the doc once: paragraphs/text under a wpsShape subtree or inside a
    // textbox node are the textbox bucket, everything else the body bucket.
    let bodyText = "";
    let bodyParas = 0;
    let shapeText = "";
    let shapeParas = 0;
    const walk = (node: PMNode, inShape: boolean): void => {
      const shape = inShape || node.type.name === "wpsShape" || node.type.name === "textbox";
      if (node.type.name === "paragraph") {
        if (shape) {
          shapeParas++;
          shapeText += `${node.textContent}\n`;
        } else {
          bodyParas++;
          bodyText += `${node.textContent}\n`;
        }
        return;
      }
      node.forEach((child) => walk(child, shape));
    };
    walk(editor.state.doc, false);
    // Footnotes/endnotes — documentExtras note bodies are paragraph JSON.
    const extras =
      (
        editor.state.doc.attrs as {
          documentExtras?: {
            footnotes?: Array<{ children?: JSONContent[] }>;
            endnotes?: Array<{ children?: JSONContent[] }>;
          };
        }
      ).documentExtras ?? {};
    let notesText = "";
    let notesParas = 0;
    const jsonText = (node: JSONContent): string =>
      (typeof node.text === "string" ? node.text : "") +
      (node.content ?? []).map(jsonText).join("");
    for (const channel of [extras.footnotes, extras.endnotes]) {
      for (const note of channel ?? []) {
        for (const para of note.children ?? []) {
          notesParas++;
          notesText += `${jsonText(para)}\n`;
        }
      }
    }
    const counted = (text: string, paras: number): WordCountStats => ({
      pages: this.#pages.length,
      words: wordCounter(text),
      charsWithSpaces: textCounter(text),
      charsNoSpaces: textCounter(text.replace(/\s+/g, "")),
      paragraphs: paras,
      lines: this.#layoutLines(),
    });
    dialog.stats = JSON.stringify(counted(bodyText, bodyParas));
    const merged = {
      text: bodyText + shapeText + notesText,
      paras: bodyParas + shapeParas + notesParas,
    };
    dialog.statsExtra = JSON.stringify(counted(merged.text, merged.paras));
    dialog.show();
  }

  /** The laid-out line total (paragraph blocks across every page). */
  #layoutLines(): number {
    let lines = 0;
    for (const page of this.#pages) {
      for (const item of page.items) {
        if (item.block.kind === "paragraph") lines += item.block.lines.length;
      }
    }
    return lines;
  }

  /** Symbol dialog Insert → drop the picked character at the caret (the
   *  dialog stays open, Word-style, so several symbols can go in a row). */
  readonly #onSymbolInsert = (event: CustomEvent<{ char?: string }>): void => {
    const char = event.detail?.char;
    if (!char) return;
    this.#bridge?.focus();
    (this.#bridge?.activeEditor() ?? this.editor)?.commands.insertContent(char);
  };

  // The Paragraph dialog's OK — stamp its patch onto every selected paragraph
  // in the editor input currently routes into (a furniture story's editor
  // while a story is open, else the main document).
  // The Font dialog's prefill — the selection's first text run decides every
  // field (Word reads the same way; a mixed-format selection shows the first
  // run's values). Underline falls back to the textStyle attr channel when no
  // underline mark is present (both carry the same w:u shape).
  #runStateOf(state: EditorState): FontDialogPatch {
    const seen = new Map<string, Record<string, unknown>>();
    state.doc.nodesBetween(state.selection.from, state.selection.to, (node) => {
      if (seen.size > 0) return false;
      if (!node.isText) return true;
      for (const m of node.marks)
        if (!seen.has(m.type.name)) seen.set(m.type.name, m.attrs as Record<string, unknown>);
      return false;
    });
    const ts = seen.get("textStyle") ?? {};
    const um = seen.get("underline") as
      | { style?: string | null; color?: string | null }
      | undefined;
    const tsU = ts.underline as { type?: string; color?: string } | undefined;
    const str = (v: unknown): string | null => (typeof v === "string" && v ? v : null);
    return {
      font: str(ts.font),
      size: typeof ts.size === "number" || typeof ts.size === "string" ? String(ts.size) : null,
      bold: seen.has("bold") || ts.bold === true,
      italic: seen.has("italic") || ts.italic === true,
      underlineStyle: um
        ? (str(um.style) ?? "single")
        : tsU && tsU.type && tsU.type !== "none"
          ? tsU.type
          : null,
      underlineColor: um ? str(um.color) : str(tsU?.color),
      strike: seen.has("strike") || ts.strike === true,
      doubleStrike: ts.doubleStrike === true,
      superscript: seen.has("superscript"),
      subscript: seen.has("subscript"),
      smallCaps: ts.smallCaps === true,
      allCaps: ts.allCaps === true,
      hidden: ts.vanish === true,
    };
  }

  // The table grid's pick (hover grid or the classic dialog shape) — the
  // engine's insert-table takes rows/cols (Word's 3×3 preset is the default).
  readonly #onTableInsert = (event: CustomEvent<{ rows?: number; cols?: number }>): void => {
    const { rows, cols } = event.detail ?? {};
    const target = this.#bridge?.activeEditor() ?? this.editor;
    target?.commands["insert-table"]?.({ rows, cols });
  };

  /** Insert Bookmark — prompt for a name (Word's rules: starts with a letter
   *  or CJK char, no spaces), then wrap the selection with a
   *  bookmarkStart/bookmarkEnd passthrough pair in one transaction (the start
   *  goes before `from`, the end after `to` — +1 shifts past the start atom
   *  the first step added). Round-trips verbatim through DOCX. */
  #insertBookmark(): void {
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!editor) return;
    const name = window.prompt(t("bookmark.prompt", this))?.trim();
    if (name == null) return;
    if (!/^[A-Za-z一-鿿぀-ヿ][^\s]*$/.test(name) || name.length > 40) {
      window.alert(t("bookmark.invalid", this));
      return;
    }
    const id = this.#dialogs.nextBookmarkId(editor);
    const seed = (data: object): JSONContent =>
      ({
        type: "inlinePassthrough",
        attrs: { data: JSON.stringify(data) },
      }) as JSONContent;
    const { from, to } = editor.state.selection;
    const start = editor.schema.nodeFromJSON(seed({ bookmarkStart: { id, name } }));
    const end = editor.schema.nodeFromJSON(seed({ bookmarkEnd: { id } }));
    editor.view.dispatch(editor.state.tr.insert(from, start).insert(to + 1, end));
  }

  /** Insert → Equation — drop one placeholder template (fraction / script /
   *  radical / sum / integral) at the caret as a math passthrough atom
   *  (Word's Insert → Symbols → Equation gallery). Each argument is an empty
   *  run — the □ slot; the radical's absent degree reads as the square root
   *  (degHide follows). Round-trips verbatim through DOCX; the projection
   *  paints the placeholder box until a math editor lands. */
  #insertEquation(template: string): void {
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!editor) return;
    const slot = (): object => ({ text: "" });
    const templates: Record<string, object> = {
      // Alt+= inserts a blank equation — one empty run to type into.
      plain: { text: "" },
      fraction: { fraction: { numerator: [slot()], denominator: [slot()] } },
      superScript: { superScript: { children: [slot()], superScript: [slot()] } },
      radical: { radical: { children: [slot()] } },
      sum: {
        sum: {
          children: [slot()],
          subScript: [slot()],
          superScript: [slot()],
          properties: { limitLocation: "undOvr" },
        },
      },
      integral: {
        integral: {
          children: [slot()],
          subScript: [slot()],
          superScript: [slot()],
          properties: { limitLocation: "subSup" },
        },
      },
    };
    const shape = templates[template];
    if (!shape) return;
    const seed: JSONContent = {
      type: "inlinePassthrough",
      attrs: { data: JSON.stringify({ math: { equations: [[shape]] } }) },
    };
    const node = editor.schema.nodeFromJSON(seed);
    // One transaction: insert the atom and wrap it in a NodeSelection — the
    // selection rides the new atom, keeping the equation context tab alive
    // (a bare insert leaves the caret behind it and the tab would blink off).
    const pos = editor.state.selection.from;
    const tr = editor.state.tr.insert(pos, node);
    tr.setSelection(NodeSelection.create(tr.doc, pos));
    editor.view.dispatch(tr.scrollIntoView());
  }

  /** The equation context tab's symbol grid: drop the glyph at the caret.
   *  When the selection rides the math atom, hand the selection back to it
   *  afterwards — the atom shifts by the inserted glyph — so the tab stays
   *  up and symbols can be typed in a run. (insertContent would replace the
   *  NodeSelection's whole atom, so this goes through the transaction.) */
  #insertEquationSymbol(char: string): void {
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!editor || !char) return;
    const touching = mathAtomAt(editor.state);
    if (!touching) {
      editor.commands.insertContent(char);
      return;
    }
    const data = insertMathSymbol(String(touching.node.attrs.data ?? "{}"), char);
    if (!data) return;
    const tr = editor.state.tr.setNodeMarkup(touching.pos, undefined, {
      ...touching.node.attrs,
      data,
    });
    tr.setSelection(NodeSelection.create(tr.doc, touching.pos));
    editor.view.dispatch(tr.scrollIntoView());
  }

  /** Merge-field dialog commit — seed the picked field at the caret. */
  readonly #onMergeFieldOk = (event: Event): void => {
    const { name } = (event as CustomEvent<{ name?: string }>).detail ?? {};
    if (name) this.#merge.insertMergeField(name);
  };

  /** The render's preview view — the document JSON with every merge field's
   *  chevron swapped to the previewed recipient's value (identity when the
   *  preview is off). Runs before compile so measure and paint agree. */
  #mergedView(doc: JSONContent): JSONContent {
    const row = this.#merge.previewRow();
    if (row === null) return doc;
    const recipients = this.#merge.recipients();
    return recipients ? applyRecipientsRow(doc, recipients, row) : doc;
  }

  /** Finish & Merge — assemble one document from the recipient rows (Word's
   *  Edit Individual Documents): "letters" clones the body once per row as
   *  its own section (each clone's last paragraph carries the body sectPr,
   *  closing the section the way OOXML wants); "directory" streams every
   *  record into one continuous body. The result downloads as a .docx. */
  async #finishMerge(mode: "edit" | "print" | "email"): Promise<void> {
    if (mode !== "edit" || !this.editor) return;
    const recipients = this.#merge.recipients();
    if (!recipients) return;
    // Prepare images once on a clone — the per-row merges below then carry
    // embedded data and skip the fetch.
    const json = structuredClone(this.getJSON());
    await prepareDocument(json);
    const body = json.content ?? [];
    const bodyAttrs = (json.attrs ?? {}) as {
      sectionProperties?: SectionPropertiesOptions | null;
    };
    const rows =
      this.#merge.mergeType() === "directory"
        ? [recipients.rows.map((_, i) => i)]
        : recipients.rows.map((_, i) => [i]);
    const content: JSONContent[] = [];
    rows.forEach((rowIndexes, copy) => {
      const last = copy < rows.length - 1;
      for (const row of rowIndexes) {
        const view = applyRecipientsRow({ ...json, content: body }, recipients, row);
        for (const [index, block] of (view.content ?? []).entries()) {
          if (last && block.type === "paragraph" && index === (view.content?.length ?? 0) - 1) {
            content.push({
              ...block,
              attrs: {
                ...block.attrs,
                sectionProperties: structuredClone(bodyAttrs.sectionProperties ?? null),
              },
            });
          } else {
            content.push(block);
          }
        }
      }
    });
    const buffer = await generateDOCX(
      { ...json, content },
      { prepare: false, packer: { type: "uint8array" } },
    );
    const blob = new Blob([buffer as BlobPart], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = "mail-merge.docx";
    anchor.click();
    URL.revokeObjectURL(url);
  }

  /** Insert → Link / Ctrl+K / right-click Edit Link: open the hyperlink dialog
   *  prefilled from the selection — its text and the link mark riding it (a
   *  caret inside a link edits the whole one via extendMarkRange at commit). */
  #insertLink(): void {
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!editor) return;
    const { empty, from, to } = editor.state.selection;
    (
      this.shadowRoot?.querySelector("docen-link-dialog") as {
        show(values?: Partial<LinkValues>): void;
      } | null
    )?.show({
      text: empty ? "" : editor.state.doc.textBetween(from, to, " "),
      href: editor.getAttributes("link").href as string | undefined,
    });
  }

  // The Link dialog's OK — Word's Insert Link semantics: an empty address
  // removes an existing link; a selection gets marked (its text replaced when
  // the dialog's display text was edited); an empty selection inserts fresh
  // display text carrying the mark.
  readonly #onLinkOk = (event: CustomEvent<LinkValues | undefined>): void => {
    const values = event.detail;
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!values || !editor) return;
    this.#bridge?.focus();
    const raw = values.href.trim();
    // The link mark riding the selection, if any.
    const existing = editor.getAttributes("link").href as string | undefined;
    if (raw === "") {
      if (existing) editor.chain().focus().extendMarkRange("link").unsetLink().run();
      return;
    }
    // `#name` stays a bookmark anchor; bare hosts gain the https scheme.
    const href = raw.startsWith("#") || /^[a-z][a-z0-9+.-]*:/i.test(raw) ? raw : `https://${raw}`;
    const mark = [
      { type: "link", attrs: { href, target: href.startsWith("#") ? null : "_blank" } },
      { type: "textStyle", attrs: { style: "Hyperlink" } },
    ] as const;
    const { empty, from, to } = editor.state.selection;
    if (!empty) {
      const text = values.text.trim();
      const selected = editor.state.doc.textBetween(from, to, " ");
      if (text && text !== selected) {
        // The display text was edited — replace the selection with the fresh
        // marked run (one undo step).
        editor.commands.insertContentAt({ from, to }, { type: "text", text, marks: [...mark] });
        return;
      }
      // Word stamps hyperlink runs with the "Hyperlink" character style —
      // that style (not the w:hyperlink element) paints links blue.
      editor.chain().focus().extendMarkRange("link").setLink({ href }).run();
      editor.commands.setMark("textStyle", { style: "Hyperlink" });
      return;
    }
    // No selection: the display text inserts marked.
    const text = values.text.trim();
    if (!text) return;
    editor.commands.insertContent({ type: "text", text, marks: [...mark] });
  };

  /** The href of the link mark at the caret (the context menu's open/copy
   *  source; the right-click collapsed the caret onto the link first), or
   *  null. */
  #hrefAtCaret(): string | null {
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!editor) return null;
    const mark = editor.state.doc
      .resolve(Math.min(editor.state.selection.from, editor.state.doc.content.size))
      .marks()
      .find((m) => m.type.name === "link");
    const href = mark?.attrs.href;
    return typeof href === "string" && href ? href : null;
  }

  /** Ctrl+Click / Open Hyperlink on a `#name` link — place the caret past the
   *  matching bookmarkStart atom and scroll it into view (Word scrolls to the
   *  bookmark). No matching bookmark is a no-op. */
  #jumpToBookmark(name: string): void {
    const editor = this.editor;
    if (!editor) return;
    let target: number | null = null;
    editor.state.doc.descendants((child, pos) => {
      if (target != null || child.type.name !== "inlinePassthrough") return;
      try {
        const data = JSON.parse(String(child.attrs?.data ?? "{}")) as {
          bookmarkStart?: { name?: string };
        };
        if (data.bookmarkStart?.name === name) target = pos + child.nodeSize;
      } catch {
        // opaque verbatim blob — not a bookmark
      }
    });
    if (target == null) return;
    this.#setTextSelection(target);
    this.#bridge?.scrollIntoView(target);
  }

  /** References → Next Footnote: place the caret on the next
   *  footnote/endnote reference after the selection (document order); none is
   *  a no-op (Word steps through its notes without wrapping). */
  #jumpNextNote(): void {
    const editor = this.editor;
    if (!editor) return;
    const { from } = editor.state.selection;
    let target: number | null = null;
    editor.state.doc.descendants((child, pos) => {
      if (target != null) return false;
      if (pos <= from || child.type.name !== "inlinePassthrough") return;
      try {
        const data = JSON.parse(String(child.attrs?.data ?? "{}")) as Record<string, unknown>;
        if ("footnoteReference" in data || "endnoteReference" in data) target = pos;
      } catch {
        // opaque verbatim blob — not a note reference
      }
    });
    // After the leaf atom (pos is its left edge) so the caret sits past it.
    if (target != null) {
      this.#setTextSelection(target + 1);
      this.#bridge?.scrollIntoView(target + 1);
    }
  }

  /** References → Previous Footnote: place the caret on the previous
   *  footnote/endnote reference before the selection (document order). */
  #jumpPreviousNote(): void {
    const editor = this.editor;
    if (!editor) return;
    const { from } = editor.state.selection;
    let target: number | null = null;
    editor.state.doc.descendants((child, pos) => {
      if (pos >= from || child.type.name !== "inlinePassthrough") return;
      try {
        const data = JSON.parse(String(child.attrs?.data ?? "{}")) as Record<string, unknown>;
        if ("footnoteReference" in data || "endnoteReference" in data) target = pos;
      } catch {
        // opaque verbatim blob — not a note reference
      }
    });
    if (target != null) {
      this.#setTextSelection(target + 1);
      this.#bridge?.scrollIntoView(target + 1);
    }
  }

  /** Right-click on the canvas — Word's context menu, rebuilt per click.
   *  Clicking outside the selection first moves the caret there (Word's
   *  behavior), the clipboard section appears only with a selection, and a
   *  click on a hyperlink swaps the Link item for Edit/Remove. Menu items
   *  dispatch the same command ids as the ribbon, so #onCommand handles them.
   *  While a furniture story (header/footer) is being edited the positions
   *  belong to the story's editor, which these main-story commands cannot
   *  target — suppress the menu there. */
  readonly #onContextMenu = (event: MouseEvent): void => {
    const menu = this.shadowRoot?.querySelector("docen-context-menu") ?? null;
    const editor = this.editor;
    if (!menu || !editor || !event.composedPath().includes(menu)) return;
    if (this.#bridge?.storyKind() != null) {
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    // Word: a right-click on a picture selects it and shows the picture menu
    // instead of the text menu — the caret-based branches below never run.
    if (this.#bridge?.selectDrawingAtClient(event.clientX, event.clientY)) {
      const items: RibbonMenuItem[] = [];
      // The clipboard entries work on a NodeSelection: the slice payload
      // carries the whole drawing, deleteSelection cuts it.
      items.push({ text: t("context.cut", this), event: "cut" });
      items.push({ text: t("context.copy", this), event: "copy" });
      items.push({ text: "-" });
      items.push({ text: t("context.bring-forward", this), event: "bring-forward" });
      items.push({ text: t("context.send-backward", this), event: "send-backward" });
      items.push({ text: t("context.bring-to-front", this), event: "bring-to-front" });
      items.push({ text: t("context.send-to-back", this), event: "send-to-back" });
      // The numeric layout dialog needs an offset-anchored floating drawing —
      // an inline picture has no offset to edit.
      items.push({
        text: t("context.size-position", this),
        event: "drawing-properties",
        ...(this.#drawingStateOf() ? {} : { disabled: true }),
      });
      // Crop edits the picture's source — a shape has no source of its own.
      items.push({
        text: t("context.crop", this),
        event: "drawing-crop",
        ...(this.#selectedImage() ? {} : { disabled: true }),
      });
      // Reset Crop — only meaningful when the picture actually carries one.
      items.push({
        text: t("context.crop-reset", this),
        event: "drawing-crop-reset",
        ...(this.#selectedImageHasCrop() ? {} : { disabled: true }),
      });
      items.push({ text: "-" });
      items.push({ text: t("context.delete-picture", this), event: "delete-picture" });
      menu.setAttribute("items", JSON.stringify(items));
      return;
    }
    const { selection } = editor.state;
    const pos = this.#bridge?.posAtClient(event.clientX, event.clientY) ?? null;
    const inSelection =
      !selection.empty && pos != null && pos >= selection.from && pos <= selection.to;
    const onLink =
      pos != null &&
      editor.state.doc
        .resolve(Math.min(Math.max(pos, 0), editor.state.doc.content.size))
        .marks()
        .some((m) => m.type.name === "link");
    // The click sits inside a table when any ancestor (nearest wins for the
    // command) is a table node — Word then carries table entries on the menu.
    const inTable =
      pos != null &&
      (() => {
        const $p = editor.state.doc.resolve(
          Math.min(Math.max(pos, 0), editor.state.doc.content.size),
        );
        for (let d = $p.depth; d > 0; d -= 1) {
          if ($p.node(d).type === editor.state.schema.nodes.table) return true;
        }
        return false;
      })();
    // Word: a right-click outside the selection collapses the caret there.
    if (pos != null && !inSelection) editor.commands.setTextSelection(pos);
    // Word's spelling menu: a right-click on a flagged word leads with its
    // suggestions and the ignore levels. activateAt marks it active so the
    // shared replace/ignore commands below act on this occurrence.
    const spellingHit = pos != null ? this.#spelling.activateAt(pos) : null;
    const items: RibbonMenuItem[] = [];
    if (spellingHit) {
      const suggestions = spellSuggestions(spellingHit.word);
      if (suggestions.length) {
        for (const suggestion of suggestions) {
          items.push({ text: suggestion, event: "spell-pick", value: suggestion });
        }
      } else {
        items.push({ text: t("spelling.no-suggestions", this), disabled: true });
      }
      items.push({ text: "-" });
      items.push({ text: t("spelling.ignore-once", this), event: "spell-ignore-once" });
      items.push({ text: t("spelling.ignore-all", this), event: "spell-ignore-all" });
      items.push({ text: t("spelling.add", this), event: "spell-add" });
      items.push({ text: "-" });
    }
    if (inSelection) {
      items.push({ text: t("context.cut", this), event: "cut" });
      items.push({ text: t("context.copy", this), event: "copy" });
    }
    items.push({ text: t("context.paste", this), event: "paste" });
    items.push({
      text: t("context.keep-text-only", this),
      event: "paste",
      value: "keep-text-only",
    });
    items.push({ text: "-" });
    if (onLink) {
      items.push({ text: t("context.open-link", this), event: "open-link" });
      items.push({ text: t("context.copy-link", this), event: "copy-link" });
      items.push({ text: t("context.edit-link", this), event: "link" });
      items.push({ text: t("context.unlink", this), event: "unset-link" });
      items.push({ text: "-" });
      items.push({ text: t("context.comment", this), event: "new-comment" });
      items.push({ text: "-" });
    } else if (inSelection) {
      items.push({ text: t("context.link", this), event: "link" });
      items.push({ text: t("context.comment", this), event: "new-comment" });
      items.push({ text: "-" });
    }
    // Word: a right-click on a note reference offers edit/delete for the
    // referenced note's body (the caret was collapsed onto the atom above).
    const note = this.#dialogs.noteTarget();
    if (note) {
      const noun = note.kind === "endnote" ? "endnote" : "footnote";
      items.push({ text: t(`context.edit-${noun}`, this), event: "edit-note" });
      items.push({ text: t(`context.delete-${noun}`, this), event: "delete-note" });
      items.push({ text: "-" });
    }
    // A right-click on a field atom offers update (Word's F9) / edit; a form
    // checkbox offers the flip instead (nothing to update).
    const field = this.#dialogs.fieldTarget();
    if (field) {
      if (field.ref.kind === "formField") {
        items.push({
          text: t(field.ref.checked ? "context.uncheck" : "context.check", this),
          event: "toggle-field-checkbox",
        });
      } else {
        items.push({ text: t("context.update-field", this), event: "update-field" });
        items.push({ text: t("context.edit-field", this), event: "edit-field" });
        items.push({ text: t("context.update-all-fields", this), event: "update-all-fields" });
      }
      items.push({ text: "-" });
    }
    items.push({ text: t("context.select-all", this), event: "select" });
    if (inTable) {
      items.push({ text: "-" });
      items.push({ text: t("ribbon.cmd.insert-row-above", this), event: "insert-row-above" });
      items.push({ text: t("ribbon.cmd.insert-row-below", this), event: "insert-row-below" });
      items.push({ text: t("ribbon.cmd.insert-column-left", this), event: "insert-column-left" });
      items.push({ text: t("ribbon.cmd.insert-column-right", this), event: "insert-column-right" });
      items.push({ text: "-" });
      items.push({ text: t("ribbon.cmd.delete-row", this), event: "delete-row" });
      items.push({ text: t("ribbon.cmd.delete-column", this), event: "delete-column" });
      items.push({ text: t("context.delete-table", this), event: "delete-table" });
      // Word's merge/split + AutoFit + the Properties entry close the table
      // menu (commands shared with the Table Layout tab).
      items.push({ text: "-" });
      items.push({ text: t("ribbon.cmd.merge-cells", this), event: "merge-cells" });
      items.push({ text: t("ribbon.cmd.split-cell", this), event: "split-cell" });
      items.push({ text: t("ribbon.opt.autofit-contents", this), event: "autofit-contents" });
      items.push({ text: t("ribbon.opt.autofit-window", this), event: "autofit-window" });
      items.push({ text: "-" });
      items.push({ text: t("context.table-properties", this), event: "table-properties" });
    }
    menu.setAttribute("items", JSON.stringify(items));
  };

  /** Insert → Text Box / Shapes: a standalone wps shape run, floating
   *  wrap-none. Without a rect (Text Box, and the drawer's landing spot for
   *  a bare click it cannot resolve) the shape centers on the page at Word's
   *  2" × 1.2" default; a draw rect (page-local px) fixes both. The text box
   *  carries Word's plain look — white fill, accent-1 hairline — and an
   *  editable empty body (the PM `content`); a gallery shape carries its
   *  preset geometry with the accent fill instead. */
  #insertShapeAt(
    preset: string | undefined,
    rect?: {
      page: number;
      x: number;
      y: number;
      w: number;
      h: number;
      flipH?: boolean;
      flipV?: boolean;
    },
  ): void {
    // Insert into the story the caret lives in — a header/footer story must
    // receive the shape, not the stale main-doc selection behind it.
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!editor) return;
    const geometry: Record<string, unknown> = rect
      ? {
          transformation: {
            width: Math.max(1, Math.round(rect.w * EMU_PER_PX)),
            height: Math.max(1, Math.round(rect.h * EMU_PER_PX)),
            // A line drawn right-to-left / bottom-to-top mirrors its diagonal
            // (the preset path always runs corner to corner, top-left first).
            ...(rect.flipH ? { flipHorizontal: true } : {}),
            ...(rect.flipV ? { flipVertical: true } : {}),
          },
          floating: {
            horizontalPosition: { relative: "page", offset: Math.round(rect.x * EMU_PER_PX) },
            verticalPosition: { relative: "page", offset: Math.round(rect.y * EMU_PER_PX) },
            wrap: { type: "none" },
          },
        }
      : {
          // Word's plain text box default: 2" × 1.2".
          transformation: { width: 1828800, height: 1097280 },
          floating: {
            horizontalPosition: { relative: "page", align: "center" },
            verticalPosition: { relative: "page", align: "center" },
            wrap: { type: "none" },
          },
        };
    if (preset) {
      geometry.geometry = preset;
      // The theme's accent-1 pair (fill + its darkened outline) — the same
      // look Word gives a fresh shape; the projection paints flat hex.
      geometry.fill = { type: "solid", color: "4472C4" };
      geometry.outline = { color: "2F528F", width: 12700 };
    } else {
      geometry.fill = { type: "solid", color: "FFFFFF" };
      geometry.outline = { color: "4472C4", width: 12700 };
    }
    editor.commands.insertContentAt(editor.state.selection.from, {
      type: "wpsShape",
      attrs: { wpsShape: geometry },
      content: [{ type: "paragraph" }],
    } as JSONContent);
  }

  /** WordArt — a centered text box whose single run carries the preset look
   *  (large, bold, theme accent); Word 2013+ models WordArt the same way. */
  #insertWordArt(): void {
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!editor) return;
    editor.commands.insertContentAt(editor.state.selection.from, {
      type: "wpsShape",
      attrs: {
        wpsShape: {
          transformation: { width: 3657600, height: 914400 },
          fill: { type: "solid", color: "FFFFFF" },
          outline: { color: "4472C4", width: 12700 },
          floating: {
            horizontalPosition: { relative: "page", align: "center" },
            verticalPosition: { relative: "page", align: "center" },
            wrap: { type: "none" },
          },
        },
      },
      content: [
        {
          type: "paragraph",
          content: [
            {
              type: "text",
              text: t("wordArt.placeholder", this),
              marks: [{ type: "textStyle", attrs: { size: 48, bold: true, color: "4472C4" } }],
            },
          ],
        },
      ],
    } as JSONContent);
  }

  /** Blank Page — two page breaks at the caret: the rest of the current page
   *  stays empty and a full empty page follows (Word's Blank Page). */
  #insertBlankPage(): void {
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!editor) return;
    editor
      .chain()
      .insertContentAt(editor.state.selection.from, { type: "pageBreak" } as JSONContent)
      .insertContentAt(editor.state.selection.from, { type: "pageBreak" } as JSONContent)
      .run();
  }

  /** Cover Page — a title block at the document start (title/subtitle/author/
   *  company/date, centered and oversized) followed by a page break. */
  #insertCoverPage(): void {
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!editor) return;
    const centered = (text: string, attrs: Record<string, unknown>): JSONContent =>
      ({
        type: "paragraph",
        attrs: { alignment: "center" },
        content: text ? [{ type: "text", text, marks: [{ type: "textStyle", attrs }] }] : undefined,
      }) as JSONContent;
    editor.commands.insertContentAt(1, [
      { type: "paragraph" } as JSONContent,
      centered(t("coverPage.title", this), { size: 56, bold: true, color: "2E74B5" }),
      centered(t("coverPage.subtitle", this), { size: 28, color: "595959" }),
      { type: "paragraph" } as JSONContent,
      centered(t("coverPage.author", this), { size: 24 }),
      centered(t("coverPage.company", this), { size: 22, color: "595959" }),
      centered(
        new Intl.DateTimeFormat(undefined, {
          year: "numeric",
          month: "long",
          day: "numeric",
        }).format(new Date()),
        { size: 22 },
      ),
      { type: "pageBreak" } as JSONContent,
    ]);
  }

  /** Date and Time — static formatted text, or a DATE field ("update
   *  automatically") whose cached result renders on canvas and refreshes
   *  when Word updates fields. */
  #insertDateTime(detail: { text: string; instruction?: string }): void {
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!editor || !detail?.text) return;
    const node: JSONContent = detail.instruction
      ? ({
          type: "inlinePassthrough",
          attrs: {
            data: JSON.stringify({
              simpleField: { instruction: detail.instruction, cachedValue: detail.text },
            }),
          },
        } as JSONContent)
      : ({ type: "text", text: detail.text } as JSONContent);
    editor.commands.insertContentAt(editor.state.selection.from, node);
  }

  /** Custom Table of Contents — run the toc command with the dialog's picks,
   *  then the same repaginate-and-update pass the plain toc uses. */
  #insertCustomToc(detail: {
    headingRange: string;
    leader: string;
    showPageNumbers: boolean;
    alignPageNumbers: boolean;
  }): void {
    const editor = this.#bridge?.activeEditor() ?? this.editor;
    if (!editor) return;
    const pageOf = (pos: number): number | null => {
      const page = this.#bridge?.pageOf(pos);
      return typeof page === "number" ? page + 1 : null;
    };
    const tabPositionTw = this.#flow
      ? Math.round(this.#flow.contentWidthPx / twipToPx(1))
      : undefined;
    if (editor.commands.toc(pageOf, tabPositionTw, detail)) {
      requestAnimationFrame(() =>
        requestAnimationFrame(() => editor.commands["update-toc"](pageOf, tabPositionTw)),
      );
    }
  }

  /** Object → Text from File — read a plain-text file in at the caret, one
   *  paragraph per line (Word's Insert File). */
  #insertFileText(): void {
    const input = this.shadowRoot?.querySelector<HTMLInputElement>("#text-input");
    if (!input) return;
    input.onchange = () => {
      const file = input.files?.[0];
      input.value = "";
      if (!file) return;
      void file.text().then((text) => {
        const editor = this.#bridge?.activeEditor() ?? this.editor;
        if (!editor || !text) return;
        const paragraphs = text.split(/\r\n|\n|\r/).map(
          (line) =>
            ({
              type: "paragraph",
              content: line ? [{ type: "text", text: line }] : undefined,
            }) as JSONContent,
        );
        editor.commands.insertContentAt(editor.state.selection.from, paragraphs);
      });
    };
    input.click();
  }

  readonly #onCommand = (event: CustomEvent<{ event?: string; value?: string }>): void => {
    const { event: name, value } = event.detail ?? {};
    if (typeof name !== "string") return;
    // Read-only documents (Viewing mode) reject document-changing commands —
    // the viewless editor has no DOM surface to refuse them, so the gate
    // lives here (Word's read-only ribbon). Chrome actions and clipboard
    // reads stay live.
    const activeEditor = this.#activeEditor();
    if (activeEditor && !activeEditor.isEditable && !READONLY_LIVE.has(name)) {
      return;
    }
    // UI chrome actions are handled locally and need no Tiptap editor.
    if (name === "toggle-navigation") {
      this.#togglePane("navigation");
      return;
    }
    // View → Outline: Word's outline view maps to the document-structure
    // pane here (the same tree the navigation pane shows).
    if (name === "outline") {
      this.#togglePane("navigation");
      return;
    }
    // Find (ribbon Home → Editing → Find, or Ctrl+F) → open the nav-pane search.
    if (name === "search") {
      // Find drop-down → Go To jumps to a page; the main button and Find
      // open the nav-pane search box.
      if (value === "go-to") this.#goToPage();
      else this.#navigation.openSearch();
      return;
    }
    // Replace (ribbon Home → Editing → Replace, or Ctrl+H) → Find & Replace dialog.
    // The Editing group's dialog-box launcher opens the same dialog (Word).
    if (name === "replace" || name === "find-dialog") {
      this.#navigation.openFindReplace();
      return;
    }
    // Word Count (ribbon Review → Proofing) → the statistics dialog.
    if (name === "word-count") {
      this.#showWordCount();
      return;
    }
    // Compress Pictures (Picture Format → Adjust) → the compression dialog.
    if (name === "compress-pictures") {
      this.#showCompressPictures();
      return;
    }
    // Set Transparent Color (Picture Format → Color menu): arm the canvas
    // eyedropper — the next press on a picture samples its pixel.
    if (name === "picture-transparent-pick") {
      this.#armTransparentPick();
      return;
    }
    // Table Design → Draw Border: the pen pickers stamp the host pen state;
    // the painter split arms the sweep — the face toggles the pen, the
    // drop-down's eraser toggles the erase half (one painter at a time).
    if (name === "pen-style" && typeof value === "string") {
      this.#pen = { ...this.#pen, style: value };
      return;
    }
    if (name === "pen-size") {
      const size = Number(value);
      if (Number.isFinite(size) && size > 0) this.#pen = { ...this.#pen, size };
      return;
    }
    if (name === "pen-color" && typeof value === "string") {
      this.#pen = { ...this.#pen, color: value };
      return;
    }
    if (name === "border-painter") {
      const erase = value === "eraser";
      if (this.#borderPainting && this.#borderErase === erase) {
        this.#stopBorderPainting();
      } else {
        this.#armBorderPainter(erase);
      }
      return;
    }
    // Word's Group / Distribute act on the drawing multi-selection — the
    // ribbon event carries no members, so the bridge's Shift+Click set (the
    // primary plus the toggled members) assembles the payload here. Ungroup
    // needs no payload and rides the wired command directly.
    if (name === "drawing-group" || name === "drawing-distribute") {
      const editor = this.#bridge?.activeEditor() ?? this.editor;
      const members = this.#bridge?.drawingMulti();
      if (editor && members) {
        const payload = JSON.stringify({ members });
        if (name === "drawing-group") editor.commands["drawing-group"](payload);
        else editor.commands["drawing-distribute"](value, payload);
      }
      return;
    }
    // The QAT history flyout's entries arrive as undo/redo carrying their step
    // count — batch-run that many commands (each its own transaction, stop at
    // the first refusal); the value-less primary click falls through to the
    // wired single-step command.
    if ((name === "undo" || name === "redo") && value) {
      const editor = this.#bridge?.activeEditor() ?? this.editor;
      const steps = Number(value);
      if (editor && Number.isInteger(steps) && steps > 0) {
        for (let i = 0; i < steps; i++) {
          if (!(name === "redo" ? editor.commands.redo() : editor.commands.undo())) break;
        }
      }
      return;
    }
    // Repeat (QAT; F4 lives in the bridge) — retype the last plain-text
    // insertion at the caret. The bridge records it on the editor's storage;
    // both entry points read that single source.
    if (name === "repeat") {
      const editor = this.#bridge?.activeEditor() ?? this.editor;
      const repeat = (editor?.storage as { repeat?: string } | undefined)?.repeat;
      if (editor && repeat) {
        const { from, to } = editor.state.selection;
        editor.view.dispatch(editor.state.tr.insertText(repeat, from, to));
      }
      return;
    }
    // The Table button's face opens the hover grid; its dropdown's Insert
    // Table opens the classic dialog shape (both insert via table-grid:insert).
    if (name === "insert-table") {
      (
        this.shadowRoot?.querySelector("docen-table-dialog") as { show(m?: string): void } | null
      )?.show("grid");
      return;
    }
    if (name === "table-dialog") {
      (
        this.shadowRoot?.querySelector("docen-table-dialog") as { show(m?: string): void } | null
      )?.show("form");
      return;
    }
    // Page setup actions write sectionProperties; the transaction re-renders.
    // "more"/"custom" open the Page Setup dialog instead of a preset; the
    // Page Setup group's dialog-box launcher opens the same dialog.
    if (name === "page-setup-dialog") {
      this.#sections.openPageSetup();
      return;
    }
    // References → footnotes group launcher: the Word Footnote and Endnote
    // dialog (document-level numbering settings).
    if (name === "note-settings-dialog") {
      this.#openNoteSettings();
      return;
    }
    if (name === "page-size") {
      if (value === "more") this.#sections.openPageSetup();
      else this.#sections.setPageSize(value);
      return;
    }
    if (name === "orientation") {
      this.#sections.setOrientation(value);
      return;
    }
    if (name === "margins") {
      if (value === "custom") this.#sections.openPageSetup();
      else this.#sections.setMargins(value);
      return;
    }
    // Columns presets (the Layout tab's Columns menu: one/two/three);
    // More Columns opens the dialog prefilled from the current section.
    if (name === "columns") {
      if (value === "more") this.#sections.openColumnsDialog();
      else {
        const count = Number(value);
        if (count >= 1 && count <= 9) this.#sections.setColumnCount(count);
      }
      return;
    }
    // Line Numbers menu (the Layout tab): the mode writes w:lnNumType's
    // restart on the current section; "none" clears the numbering; the
    // options entry opens the Line Numbering Options dialog.
    if (name === "line-numbers") {
      if (value === "options") this.#sections.openLineNumbersOptions();
      else if (
        value === "none" ||
        value === "continuous" ||
        value === "newPage" ||
        value === "newSection"
      )
        this.#sections.setLineNumbers(value);
      return;
    }
    // AutoFit Window needs the page's text width — a layout value the command
    // layer can't see, so the host injects it as the twip value (px × 15 at
    // the layout's 96 dpi).
    if (name === "autofit-window") {
      const flow = this.#flow;
      const ed = this.#activeEditor();
      if (ed && flow && flow.contentWidthPx > 0) {
        (ed.commands as unknown as Record<string, (v?: string) => unknown>)["autofit-window"](
          String(Math.round(flow.contentWidthPx * 15)),
        );
      }
      return;
    }
    // Zoom is a canvas action (not a Tiptap command): step in, or apply a
    // preset from the split menu (200/100/75/50/page-width); the split's
    // main button sets 100%.
    if (name === "zoom") {
      this.#setZoom(this.#zoom + 10);
      return;
    }
    if (name === "zoom-100") {
      if (value === "zoom-dialog") this.#showZoomDialog();
      else if (value) this.#zoomPreset(value);
      else this.#setZoom(100);
      return;
    }
    const editor = this.editor;
    if (!editor) return;
    // Edit / View mode — toggle the editor's editable state (tab-row "Editing"
    // menu); then re-stamp the menu so its label + checked item follow. A
    // read-only protected document stays protected in Editing mode.
    if (name === "edit-mode") {
      this.#bridge?.setEditable(value !== "view" && !this.#docProtected);
      this.#syncEditModeMenu();
      return;
    }
    // "save" is a document action, not a Tiptap command — handle locally,
    // unless the host took over via docen:save (preventDefault).
    if (name === "save") {
      if (!this.#emitCancelable("docen:save")) void this.#saveAs();
      return;
    }
    // The QAT buttons re-emit the filename menu's file actions as commands
    // (those menu items ride change events instead) — same bodies as the
    // matching #onChange cases.
    if (name === "new") {
      this.#emitCancelable("docen:new");
      return;
    }
    if (name === "open") {
      if (!this.#emitCancelable("docen:open")) this.#pickFile();
      return;
    }
    if (name === "print") {
      if (!this.#emitCancelable("docen:print")) void this.#print();
      return;
    }
    // Picture needs a file picker — open it, then insert the chosen image.
    if (name === "insert-picture") {
      this.#imageInput?.click();
      return;
    }
    // Change Picture — a picker over the selected image; the picked source
    // replaces it at the same frame size (Picture Format > Adjust).
    if (name === "change-picture") {
      this.#pictureInput?.click();
      return;
    }
    // Reset Picture and Size — the natural size is a decode only the
    // browser-side painter can read (the paint's pin table), so resolve the
    // selected picture's decoded dimensions here and pass them in. An
    // unpinned or undecoded source degrades to the plain Reset Picture.
    if (name === "reset-picture-size") {
      const target = this.#bridge?.activeEditor() ?? editor;
      const sel = target.state.selection;
      const src =
        sel instanceof NodeSelection && sel.node.type.name === "image"
          ? (sel.node.attrs as { src?: unknown }).src
          : undefined;
      const image = typeof src === "string" && src ? pinImage(src) : undefined;
      const natural =
        image?.ready && image.width > 0 && image.height > 0
          ? { width: image.width, height: image.height }
          : undefined;
      this.#bridge?.focus();
      target.commands["reset-picture-size"](natural);
      return;
    }
    // Formatting marks toggle — canvas-side marks are a later milestone; the
    // host [show-marks] attribute stays the source of truth.
    if (name === "show-marks") {
      this.setShowMarks(!this.getShowMarks());
      return;
    }
    // Markdown input mode toggle — the same flag the Options dialog writes;
    // the bridge reads it per keystroke.
    if (name === "markdown-input") {
      this.#markdown = !this.#markdown;
      // The click may land outside any transaction — re-stamp the lit state.
      this.#syncFormatButtons();
      return;
    }
    // TOC insert/update — commands take the bridge's pageOf (entry page
    // numbers come from the canvas caret map; 0-based → Word's 1-based) and
    // the content-width tab stop. Inserting repaginates, so insert re-runs
    // the update once the fresh layout lands (Word's insert-then-update-
    // fields behavior). remove-toc drops the block; update-toc-page is
    // Word's "update page numbers only".
    if (
      name === "toc" ||
      name === "update-toc" ||
      name === "remove-toc" ||
      name === "update-toc-page"
    ) {
      // Insert/update in the story the caret lives in (a header/footer story
      // opening must not send the TOC into the stale main-doc selection).
      const target = this.#bridge?.activeEditor() ?? editor;
      const pageOf = (pos: number): number | null => {
        const page = this.#bridge?.pageOf(pos);
        return typeof page === "number" ? page + 1 : null;
      };
      const tabPositionTw = this.#flow
        ? Math.round(this.#flow.contentWidthPx / twipToPx(1))
        : undefined;
      const ran =
        name === "remove-toc"
          ? target.commands["remove-toc"]()
          : name === "update-toc-page"
            ? target.commands["update-toc-page"](pageOf)
            : target.commands[name](pageOf, tabPositionTw);
      if (name === "toc" && ran) {
        // Frame N re-flows (the bridge's raf-merged onDoc), frame N+1 the
        // caret map carries the post-insert pagination.
        requestAnimationFrame(() =>
          requestAnimationFrame(() => target.commands["update-toc"](pageOf, tabPositionTw)),
        );
      }
      return;
    }
    // Table of Figures — insert/update the caption directory (the TOC field's
    // \c switch): same story routing and post-insert update pass as the TOC.
    if (name === "table-of-figures" || name === "update-figures") {
      const target = this.#bridge?.activeEditor() ?? editor;
      const pageOf = (pos: number): number | null => {
        const page = this.#bridge?.pageOf(pos);
        return typeof page === "number" ? page + 1 : null;
      };
      const tabPositionTw = this.#flow
        ? Math.round(this.#flow.contentWidthPx / twipToPx(1))
        : undefined;
      const ran = target.commands[name](pageOf, tabPositionTw);
      if (name === "table-of-figures" && ran) {
        requestAnimationFrame(() =>
          requestAnimationFrame(() => target.commands["update-figures"](pageOf, tabPositionTw)),
        );
      }
      return;
    }
    // Index — Mark Entry prompts for the entry text and seeds an XE field at
    // the selection (the invisible marker Word hides from the page); insert
    // and update collect the XE fields into the Index-styled entry block.
    if (name === "mark-entry" || name === "insert-index" || name === "update-index") {
      const target = this.#bridge?.activeEditor() ?? editor;
      if (name === "mark-entry") {
        this.#references.markIndexEntry(target);
        return;
      }
      const pageOf = (pos: number): number | null => {
        const page = this.#bridge?.pageOf(pos);
        return typeof page === "number" ? page + 1 : null;
      };
      const tabPositionTw = this.#flow
        ? Math.round(this.#flow.contentWidthPx / twipToPx(1))
        : undefined;
      const ran = target.commands[name](pageOf, tabPositionTw);
      if (!ran) window.alert(t("index.empty", this));
      return;
    }
    // Header/Footer — the split's main action opens the story on the caret's
    // page; the drop-down carries remove + the slot-visibility flags.
    if (name === "header" || name === "footer") {
      if (value === "title-page" || value === "odd-even") {
        this.#sections.toggleSectionFlag(
          value === "title-page" ? "titlePage" : "evenAndOddHeaders",
        );
        return;
      }
      if (value === "remove-header" || value === "remove-footer") {
        this.#removeStory(name);
        return;
      }
      const page = this.#bridge?.pageOf(editor.state.selection.from);
      if (page != null) this.#bridge?.enterStory(name, page);
      return;
    }
    // The Header & Footer context tab — switch stories (the dirty close rides
    // the normal exit path), flip the same slot flags, and close.
    if (name === "goto-header" || name === "goto-footer") {
      const page =
        this.#storyPage >= 0 ? this.#storyPage : this.#bridge?.pageOf(editor.state.selection.from);
      this.#bridge?.exitStory();
      if (page != null)
        this.#bridge?.enterStory(name === "goto-header" ? "header" : "footer", page);
      return;
    }
    if (name === "close-header-footer") {
      this.#bridge?.exitStory();
      return;
    }
    if (name === "header-option") {
      if (value === "title-page" || value === "odd-even")
        this.#sections.toggleSectionFlag(
          value === "title-page" ? "titlePage" : "evenAndOddHeaders",
        );
      return;
    }
    // Page Number — the split's main button is Word's default (bottom of
    // page, centered). Top/bottom placements open the story and REPLACE its
    // content with the preset paragraph (picking a placement states the
    // intent outright; undo keeps the previous furniture reachable), and the
    // normal exit persists the slots. Current-position presets splice into
    // the caret's paragraph — the active story when one is open, else the
    // body.
    if (name === "page-number") {
      const placement = value ?? "page-bottom-center";
      if (placement === "remove-numbers") {
        this.#removePageNumbers();
        return;
      }
      if (placement === "format") {
        this.#sections.openPageNumberFormat();
        return;
      }
      if (placement.startsWith("cur-")) {
        (this.#bridge?.activeEditor() ?? editor).commands.insertContent(
          pageNumberInlinePreset(placement),
        );
        return;
      }
      const storyTarget = pageNumberStoryKind(this.#storyKind, placement);
      if (storyTarget.active) {
        this.#bridge?.activeEditor().commands.setContent(pageNumberStoryPreset(placement));
        return;
      }
      const page = this.#bridge?.pageOf(editor.state.selection.from);
      if (page == null) return;
      if (this.#bridge?.enterStory(storyTarget.kind, page))
        this.#bridge.activeEditor().commands.setContent(pageNumberStoryPreset(placement));
      return;
    }
    // Symbol — open the character grid dialog; the insertion arrives via the
    // dialog's symbol:insert event (it stays open for several inserts).
    if (name === "symbol") {
      (this.shadowRoot?.querySelector("docen-symbol-dialog") as { show(): void } | null)?.show();
      return;
    }
    // Paragraph — open the dialog prefilled from the caret paragraph's attrs;
    // the commit arrives via paragraph:ok (stamped by paragraph-dialog-apply).
    if (name === "paragraph-dialog") {
      const target = this.#bridge?.activeEditor() ?? editor;
      const node = target?.state.selection.$from.parent;
      if (target && node?.type.name === "paragraph") {
        // Effective values (direct attrs over the style chain over docDefaults
        // — Word's cascade) drive the prefill: the unit boxes are never empty,
        // and a blind commit must not overwrite an inherited indent or spacing
        // (docDefaults' 8pt after) with an explicit 0.
        const styles = this.#docStyles(target);
        const byId = styles ? indexParagraphStyles(styles) : new Map();
        const attrs = node.attrs as Record<string, unknown>;
        const chain = mergeStyleChain(
          byId,
          (typeof attrs.style === "string" && attrs.style) || defaultParagraphStyleId(styles),
        ).paragraph;
        const ddParagraph = ((
          styles?.default as { document?: { paragraph?: Record<string, unknown> } } | undefined
        )?.document?.paragraph ?? {}) as Record<string, unknown>;
        const effective = { ...attrs };
        for (const key of ["indent", "spacing"] as const) {
          const inherited = {
            ...(typeof ddParagraph[key] === "object" && ddParagraph[key] ? ddParagraph[key] : {}),
            ...(typeof chain[key] === "object" && chain[key] ? (chain[key] as object) : {}),
          };
          const direct = attrs[key];
          effective[key] = Object.keys(inherited).length
            ? {
                ...inherited,
                ...(typeof direct === "object" && direct ? direct : {}),
              }
            : direct;
        }
        // Scalar paragraph flags cascade the same way: a null attrs slot is the
        // schema's "unset", so an explicit value on the style chain or in
        // docDefaults must win over the dialog's spec-default fallback.
        for (const key of PARAGRAPH_FLAG_KEYS) {
          const direct = attrs[key];
          effective[key] = direct ?? chain?.[key] ?? ddParagraph[key];
        }
        (
          this.shadowRoot?.querySelector("docen-paragraph-dialog") as {
            show(attrs?: Record<string, unknown>): void;
          } | null
        )?.show(effective);
      }
      return;
    }
    // Font — open the dialog prefilled from the selection's run marks; the
    // commit arrives via font:ok (#onFontDialogOk).
    if (name === "font-dialog") {
      const target = this.#bridge?.activeEditor() ?? editor;
      const dialog = this.shadowRoot?.querySelector("docen-font-dialog") as {
        show(state: FontDialogPatch): void;
      } | null;
      if (target && dialog) dialog.show(this.#runStateOf(target.state));
      return;
    }
    // Table Properties — open the dialog prefilled from the caret table's
    // attrs; the commit arrives via table-properties:ok
    // (table-properties-apply). No caret table → nothing to show.
    if (name === "table-properties") {
      const target = this.#bridge?.activeEditor() ?? editor;
      const anchor = target ? tableAncestry(target.state) : null;
      const dialog = this.shadowRoot?.querySelector("docen-table-properties-dialog") as {
        show(attrs?: Record<string, unknown>): void;
      } | null;
      if (target && anchor && dialog) {
        dialog.show(
          target.state.selection.$from.node(anchor.tableAt).attrs as Record<string, unknown>,
        );
      }
      return;
    }
    // Size and Position — open the drawing dialog prefilled from the selected
    // floating drawing; the commit arrives via drawing-properties:ok
    // (drawing-properties-apply).
    if (name === "drawing-properties") {
      const dialog = this.shadowRoot?.querySelector("docen-drawing-properties-dialog") as {
        show(state: DrawingPropertiesState): void;
      } | null;
      const state = this.#drawingStateOf();
      if (dialog && state) dialog.show(state);
      return;
    }
    // Crop — the bridge enters crop mode on the selected image (the overlay
    // previews the full source; Enter / a press outside commits, Esc cancels).
    if (name === "drawing-crop") {
      this.#bridge?.enterCropMode();
      return;
    }
    // Bookmark — prompt for a name and wrap the selection with a
    // bookmarkStart/bookmarkEnd pair (Word's Insert → Bookmark).
    if (name === "bookmark") {
      this.#insertBookmark();
      return;
    }
    // Caption — open the dialog; the commit arrives via caption:ok
    // (#dialogs.onCaptionOk, References → Captions → Insert Caption).
    if (name === "insert-caption") {
      (this.shadowRoot?.querySelector("docen-caption-dialog") as { show(): void } | null)?.show();
      return;
    }
    // Cross-reference — open the dialog over the document's candidates; the
    // commit arrives via cross-ref:ok (#dialogs.onCrossRefOk). The caret
    // position rides along for the dialog's above/below preview.
    if (name === "cross-reference") {
      const target = this.#bridge?.activeEditor() ?? editor;
      (
        this.shadowRoot?.querySelector("docen-cross-reference-dialog") as {
          show(targets: CrossReferenceTarget[], caretPos?: number): void;
        } | null
      )?.show(this.#dialogs.crossReferenceTargets(), target?.state.selection.from);
      return;
    }
    // Source Manager / Insert Citation — the same dialog in two modes (Word's
    // References → Citations & Bibliography group); commits arrive via
    // sources:ok / citation:ok (#references.onSourcesOk / onCitationOk).
    if (name === "manage-sources" || name === "insert-citation") {
      (
        this.shadowRoot?.querySelector("docen-sources-dialog") as {
          show(mode: "manage" | "cite", sources: unknown[]): void;
        } | null
      )?.show(
        name === "insert-citation" ? "cite" : "manage",
        this.#references.bibliographySources(),
      );
      return;
    }
    // Bibliography — insert (or rebuild) the Bibliography-styled block beside
    // the caret from the document's sources (#references.insertBibliography).
    if (name === "bibliography") {
      this.#references.insertBibliography();
      return;
    }
    // Mail merge — the recipients dialogs, the merge-field seeds, the preview
    // pass, and the Finish & Merge document (#merge / #finishMerge).
    if (name === "select-recipients" || name === "edit-recipients") {
      (
        this.shadowRoot?.querySelector("docen-recipients-dialog") as {
          show(recipients: unknown): void;
        } | null
      )?.show(this.#merge.recipients());
      return;
    }
    if (name === "merge-field") {
      const recipients = this.#merge.recipients();
      (
        this.shadowRoot?.querySelector("docen-merge-field-dialog") as {
          show(headers: string[]): void;
        } | null
      )?.show(recipients?.headers ?? []);
      return;
    }
    if (name === "address-block") {
      this.#merge.insertAddressBlock();
      return;
    }
    if (name === "greeting-line") {
      this.#merge.insertGreetingLine();
      return;
    }
    if (name === "preview-results") {
      this.#merge.togglePreview();
      return;
    }
    if (name === "first-record") {
      this.#merge.firstRecord();
      return;
    }
    if (name === "last-record") {
      this.#merge.lastRecord();
      return;
    }
    if (name === "start-merge") {
      // The menu picks record the document kind; the face opens the
      // recipients dialog (the merge's first step).
      if (value === "letters" || value === "directory") this.#merge.setMergeType(value);
      else
        (
          this.shadowRoot?.querySelector("docen-recipients-dialog") as {
            show(recipients: unknown): void;
          } | null
        )?.show(this.#merge.recipients());
      return;
    }
    if (name === "finish-merge") {
      void this.#finishMerge(value === "edit" || !value ? "edit" : (value as "print" | "email"));
      return;
    }
    // Footnote / Endnote — open the note dialog; the commit arrives via
    // note:ok (#dialogs.onNoteOk, References → Insert Footnote; the split's
    // endnote item shares the event, and Next Footnote steps references).
    if (name === "insert-footnote") {
      if (value === "endnote") this.#dialogs.noteInsert("endnote");
      else if (value === "next") this.#jumpNextNote();
      else if (value === "prev") this.#jumpPreviousNote();
      else this.#dialogs.noteInsert("footnote");
      return;
    }
    if (name === "edit-note") {
      this.#dialogs.noteEditAtSelection();
      return;
    }
    if (name === "delete-note") {
      this.#dialogs.noteDeleteAtSelection();
      return;
    }
    // Field — open the Field dialog (Insert → Text → Explore Quick Parts →
    // Field); the commit arrives via field:ok. The context-menu entries act
    // on the field atom under the caret (update = Word's F9).
    if (name === "insert-field") {
      this.#dialogs.fieldInsert();
      return;
    }
    if (name === "update-field") {
      this.#dialogs.fieldUpdateAtSelection();
      return;
    }
    if (name === "update-all-fields") {
      this.#dialogs.updateAllFields();
      return;
    }
    if (name === "toggle-field-codes") {
      this.toggleFieldCodes();
      return;
    }
    if (name === "edit-field") {
      this.#dialogs.fieldEditAtSelection();
      return;
    }
    // Chart — open the Edit Data grid (Chart Design tab → Data group); the
    // commit arrives via chart:ok → the chart-data-apply command.
    if (name === "chart-edit-data") {
      this.#dialogs.chartEditAtSelection();
      return;
    }
    if (name === "toggle-field-checkbox") {
      this.#dialogs.fieldToggleCheckboxAtSelection();
      return;
    }
    // Equation — insert one placeholder math template at the caret (Word's
    // Insert → Symbols → Equation gallery).
    if (name === "equation") {
      this.#insertEquation(value ? String(value) : "fraction");
      return;
    }
    if (name === "insert-symbol") {
      this.#insertEquationSymbol(value ? String(value) : "");
      return;
    }
    // Page Color — write/clear the doc-level w:background from the palette
    // (Word's Design → Page Color).
    if (name === "page-color") {
      this.#design.setPageColor(
        value as
          | string
          | { themeColor: string; val: string; themeTint?: string; themeShade?: string },
      );
      return;
    }
    // The Borders and Shading dialog entries — the border split's and the
    // page-border split's last item carry the dialog value; the source split
    // picks the tab (the remaining preset values fall through below).
    if (value === "borders-shading" && (name === "border" || name === "page-border")) {
      this.#sections.openBordersDialog(name === "page-border" ? "page" : "border");
      return;
    }
    if (name === "page-border") {
      this.#sections.setPageBorders(value);
      return;
    }
    // Paragraph Spacing presets — stamp the styles' docDefaults paragraph
    // spacing (Word's Design → Paragraph Spacing; the document-level default
    // every paragraph without explicit spacing inherits).
    if (name === "paragraph-spacing") {
      this.#design.setParagraphSpacing(typeof value === "string" ? value : undefined);
      return;
    }
    // View toggles — ruler and gridlines are paint-time view state (never in
    // the document), so the stage flips the flag and repaints.
    if (name === "toggle-ruler") {
      this.#stage?.setShowRuler(!this.#stage.showRuler);
      return;
    }
    if (name === "toggle-gridlines") {
      this.#stage?.setShowGridlines(!this.#stage.showGridlines);
      return;
    }
    // Watermark gallery — a preset id stamps the header shape, "remove"
    // strips it; the custom entry opens Word's watermark dialog (Word's
    // Design → Watermark split button).
    if (name === "watermark") {
      if (value === "custom") {
        this.#design.openWatermarkDialog();
        return;
      }
      this.#design.setWatermark(typeof value === "string" ? value : undefined);
      return;
    }
    // Fill Effects — the page background's picture fill (Word's Design →
    // Page Color → Fill Effects; the dialog commits via fill-effects:ok).
    if (name === "fill-effects") {
      this.#design.openFillEffectsDialog();
      return;
    }
    // Link — prompt for an address and mark the selection (or insert fresh
    // display text when the selection is empty).
    if (name === "link") {
      this.#insertLink();
      return;
    }
    // Context menu → Remove Hyperlink: unset the link mark across the
    // right-clicked link (extendMarkRange reaches past the caret's spot).
    if (name === "unset-link") {
      // The link mark spans the right-clicked range in whichever editor the
      // caret lives in (a furniture story has its own links).
      (this.#bridge?.activeEditor() ?? this.editor)
        ?.chain()
        .extendMarkRange("link")
        .unsetLink()
        .run();
      return;
    }
    // Context menu → Open Hyperlink: `#name` jumps to its bookmark, anything
    // else opens in a new window.
    if (name === "open-link") {
      const href = this.#hrefAtCaret();
      if (!href) return;
      if (href.startsWith("#")) this.#jumpToBookmark(href.slice(1));
      else window.open(href, "_blank", "noopener,noreferrer");
      return;
    }
    // Context menu → Copy Hyperlink: the address to the system clipboard.
    if (name === "copy-link") {
      const href = this.#hrefAtCaret();
      if (href) void navigator.clipboard.writeText(href);
      return;
    }
    // New Comment — anchor the selection (or the word at the caret) with a
    // Word comment; Edit/Delete operate on the comment covering the selection.
    if (name === "new-comment") {
      this.#comments.insertComment();
      return;
    }
    // The trailing title-bar "comment" button toggles the comments pane
    // (Word's sidebar) — it lists every comment, it does not create one.
    if (name === "comment") {
      this.#togglePane("comments");
      return;
    }
    if (name === "edit-comment") {
      this.#comments.editComment();
      return;
    }
    if (name === "delete-comment") {
      this.#comments.deleteComment();
      return;
    }
    if (name === "previous-comment") {
      this.#comments.jumpComment("previous");
      return;
    }
    if (name === "next-comment") {
      this.#comments.jumpComment("next");
      return;
    }
    // Review → Show Comments: toggle the comments pane (Word's sidebar).
    if (name === "show-comments") {
      this.#setTaskpane("comments", !this.getTaskpaneState("comments"));
      return;
    }
    // Review → Reviewing Pane: toggle the revisions pane (Word's vertical
    // reviewing pane listing every tracked change).
    if (name === "reviewing-pane") {
      this.#togglePane("revisions");
      return;
    }
    // Word's Display for Review: switch the tracked-changes projection and
    // re-render (the marks in the document are untouched — display only).
    if (name === "display-for-review") {
      if (value === "simple" || value === "all" || value === "none" || value === "original") {
        this.#markupView = value;
        this.#renderDoc(this.getJSON());
        this.#syncMarkupMenus();
      }
      return;
    }
    // Word's Specific People: scope the display to one reviewer ("all" clears
    // the filter). An author outside the filter renders as accepted (Word).
    if (name === "review-specific-people" && value) {
      this.#markupAuthors = value === "all" ? null : [value];
      this.#renderDoc(this.getJSON());
      this.#syncMarkupMenus();
      return;
    }
    // The "…All Changes Shown" sweeps accept/reject exactly what the display
    // filter shows (every revision when no filter is set).
    if (name === "accept-all-changes-shown" || name === "reject-all-changes-shown") {
      this.editor?.commands[name]?.(this.#markupAuthors ?? undefined);
      return;
    }
    // Text Box — insert a centered floating wps text box. Shapes — arm the
    // drawer with the picked preset (Word's drag-to-draw: the canvas commits
    // the draw through applyShapeDraw, which disarms — one pick, one shape).
    if (name === "text-box") {
      this.#insertShapeAt(undefined);
      return;
    }
    if (name === "shapes") {
      this.#armShapeDrawer(value ?? "rect");
      return;
    }
    // Insert → Pages menu: a cover block at the document start, or two page
    // breaks (Word's Blank Page). WordArt inserts a preset-styled text box.
    if (name === "cover-page") {
      this.#insertCoverPage();
      return;
    }
    if (name === "blank-page") {
      this.#insertBlankPage();
      return;
    }
    if (name === "wordart") {
      this.#insertWordArt();
      return;
    }
    // Date & Time — open the dialog; the commit arrives via date-time:insert
    // (static text, or a DATE field when "update automatically" is checked).
    if (name === "date-time") {
      (this.shadowRoot?.querySelector("docen-date-time-dialog") as { show(): void } | null)?.show();
      return;
    }
    // Custom Table of Contents — open the dialog; the commit arrives via
    // toc:ok (#insertCustomToc).
    if (name === "toc-dialog") {
      (this.shadowRoot?.querySelector("docen-toc-dialog") as { show(): void } | null)?.show();
      return;
    }
    // Object → Text from File — read a plain-text file at the caret (the
    // Object… OLE entry is greyed: not built).
    if (name === "insert-file-text") {
      this.#insertFileText();
      return;
    }
    // Clipboard — the selection is canvas-rendered (no DOM editor selection),
    // so copy/cut route through the bridge's lane (it pins the slice payload
    // exactly like a keyboard copy, keeping every paste entry lossless).
    if (name === "copy" || name === "cut") {
      void this.#bridge?.copySelection(name === "cut");
      return;
    }
    if (name === "paste") {
      if (value === "paste-special") {
        (
          this.shadowRoot?.querySelector("docen-paste-special-dialog") as unknown as {
            show(): void;
          } | null
        )?.show();
        return;
      }
      void this.#clipboard.paste(value === "keep-text-only");
      return;
    }
    // Home → Clipboard group launcher — the Office Clipboard pane.
    if (name === "clipboard-dialog") {
      this.#togglePane("clipboard");
      return;
    }
    // View → the four view buttons (Word's View tab): each selects a document
    // view through the `view` attribute — #applyView restages the render.
    const viewOf: Record<string, string> = {
      "print-layout": "print",
      "web-layout": "web",
      "read-mode": "read",
      draft: "draft",
    };
    if (viewOf[name]) {
      this.setAttribute("view", viewOf[name]);
      return;
    }
    // Styles group launcher (Home → Styles): the Styles task pane.
    if (name === "styles-pane") {
      this.showTaskpane("styles");
      this.#renderStylesPane();
      return;
    }
    // The style-set gallery's "document default" entry restores the styles
    // model the document opened with (the preset values are written by the
    // style-set command; only this entry needs the snapshot).
    if (name === "style-set" && value === "default") {
      this.#restoreStylesSnapshot();
      return;
    }
    // Spelling (Review → Spelling & Grammar, F7, the status-bar book):
    // re-check now, open the pane, and start at the first issue at/after the
    // caret (Word starts checking from the insertion point).
    if (name === "spell-check") {
      this.#spelling.run();
      this.#setTaskpane("proofing", true);
      const from = this.editor?.state.selection.from ?? 0;
      const issues = this.#spelling.issues();
      if (issues.length) {
        const first = issues.find((issue) => issue.from >= from) ?? issues[0];
        this.#spelling.goto(issues.indexOf(first));
      }
      return;
    }
    // The context menu's spelling group: replace with the picked suggestion
    // or apply one of the three ignore levels (the issue was activated when
    // the menu was built).
    if (name === "spell-pick") {
      this.#spelling.replace(value ?? "");
      return;
    }
    if (name === "spell-ignore-once" || name === "spell-ignore-all" || name === "spell-add") {
      this.#spelling.ignore(
        name === "spell-ignore-once" ? "once" : name === "spell-ignore-all" ? "ignore" : "add",
      );
      return;
    }
    // Language (Review → Language, the status-bar language item): the
    // proofing-language dialog for the selection.
    if (name === "language") {
      this.#onLanguageOpen();
      return;
    }
    // Phonetic guide (拼音指南, Home → Font): the per-character reading
    // dialog over the selection.
    if (name === "phonetic-guide") {
      this.#dialogs.phoneticOpen();
      return;
    }
    // Chinese Layout (中文版式, Home → Paragraph): the two-lines-in-one
    // dialog over the selection (合并字符 rides the same dialog).
    if (name === "two-lines-in-one") {
      this.#dialogs.twoInOneOpen();
      return;
    }
    // Multilevel List gallery (Home → Paragraph): the Define New Multilevel
    // List dialog — its last entry.
    if (name === "define-new-list") {
      this.#dialogs.defineListOpen();
      return;
    }
    // Editing → Select: selectAll() spans the whole document.
    if (name === "select") {
      this.#select(value);
      return;
    }
    // Format Painter — toggle capture/apply of the current run's marks.
    if (name === "format-painter") {
      this.#toggleFormatPainter();
      return;
    }
    // Built-in commands route to editor.commands.<event>(value) —
    // DocumentCommands registers every ribbon event as a native Tiptap command.
    // A user add-in overrides one by contributing a Tiptap extension whose
    // addCommands redefines the same name (Tiptap's native override mechanism).
    // They target the editor input currently routes into — while a furniture
    // story is open that's the story's editor, not the main document (whose
    // selection is stale and would be stamped instead).
    const target = this.#bridge?.activeEditor() ?? editor;
    const commands = target.commands as unknown as Record<string, (value?: string) => unknown>;
    const cmd = commands[name];
    if (typeof cmd === "function") {
      // Word's measure boxes read a bare number in the locale's unit system —
      // "5" beside "4.39 厘米" means 5cm. The commands parse bare numbers as
      // twips, so qualify before dispatch; "0" (cell-height's auto) and
      // unit-suffixed text pass through untouched.
      let arg = value;
      if (
        typeof value === "string" &&
        (name === "drawing-width" ||
          name === "drawing-height" ||
          name === "cell-width" ||
          name === "cell-height")
      ) {
        const n = Number(value.trim());
        if (value.trim() !== "" && Number.isFinite(n) && n > 0) {
          const scope = this.shadowRoot?.querySelector("docen-workspace") ?? this;
          arg = `${value.trim()}${useCmUnits(scope) ? "cm" : "in"}`;
        }
      }
      cmd(arg);
      if (name === "next-change" || name === "previous-change") {
        this.#bridge?.scrollIntoView(target.state.selection.from);
      }
      // The comboboxes keep focus to filter their lists — after a pick, hand
      // the keyboard back to the document (buttons never take it: their
      // mousedown preventDefaults).
      if (name === "font-name" || name === "font-size" || name === "style") {
        this.#bridge?.focus();
      }
      return;
    }
    // Not a Tiptap command — route to the first add-in that declares it. This
    // covers non-Tiptap actions contributed by external add-ins (e.g. a Help
    // button that opens a URL) that Tiptap can't express.
    this.dispatchCommand(name, value);
  };

  /** Menu items and the auto-save switch carry their action in `data-event`. */
  readonly #onChange = (event: Event): void => {
    // The QAT customize menu toggles bar membership (data-qat), not commands.
    const qat = (event.target as HTMLElement)?.dataset?.qat;
    if (qat) {
      this.#toggleQat(qat);
      return;
    }
    const name = (event.target as HTMLElement)?.dataset?.event;
    if (!name) return;
    switch (name) {
      case "autosave": {
        // The switch itself carries the new state; persists + (re)schedules or
        // clears the content backup.
        this.#setAutosave((event.target as HTMLInputElement).checked === true);
        break;
      }
      case "open":
        // Host can take over via docen:open (preventDefault); else open the
        // picker — #onFileChange auto-detects docx/md from the extension.
        if (!this.#emitCancelable("docen:open")) this.#pickFile();
        break;
      case "save-as":
        if (!this.#emitCancelable("docen:save-as", { format: "docx" })) void this.#saveAs("docx");
        break;
      case "save-as-markdown":
        if (!this.#emitCancelable("docen:save-as", { format: "markdown" }))
          void this.#saveAs("markdown");
        break;
      case "save-as-pdf":
        if (!this.#emitCancelable("docen:save-as", { format: "pdf" })) void this.#saveAsPdf();
        break;
      case "print":
        if (!this.#emitCancelable("docen:print")) void this.#print();
        break;
      case "properties":
        // Word's File → Info: the document properties pane.
        this.showTaskpane("properties");
        break;
      case "inspect-document":
        this.#inspectDocument();
        break;
      case "share":
        void this.#share();
        break;
      case "close":
        this.#closeDocument();
        break;
      case "new":
        // No built-in "new" — always hand to the host (docen:new).
        this.#emitCancelable("docen:new");
        break;
      case "options": {
        // Filename menu → open the Options dialog (UI language + theme +
        // spell-as-you-type + Markdown input + the document settings).
        const optionsEl = this.shadowRoot?.querySelector("docen-options-dialog");
        if (optionsEl) {
          optionsEl.setAttribute("locale", this.lang || document.documentElement.lang || "zh-CN");
          optionsEl.setAttribute("theme", this.theme ?? "light");
          optionsEl.setAttribute("proofing", String(this.#spelling.enabled()));
          optionsEl.setAttribute("markdown", String(this.#markdown));
          // The Document section seeds from the settings.xml slice; the tab
          // stop converts twips → cm (round-trip of convertMillimetersToTwip).
          const s = this.#documentSettings();
          (optionsEl as unknown as { document?: unknown }).document = {
            defaultTabStop:
              typeof s.defaultTabStop === "number"
                ? Math.round((s.defaultTabStop / (1440 / 2.54)) * 100) / 100
                : undefined,
            updateFields: s.updateFields === true,
            protection: (s.documentProtection as { edit?: string } | undefined)?.edit ?? "none",
            compatVersion: (s.compatibility as { version?: number } | undefined)?.version ?? 15,
          };
          (optionsEl as unknown as { show?: () => void }).show?.();
        }
        break;
      }
    }
  };

  /** Forward this host's `lang` attribute to the internal <docen-workspace>
   *  and notify locale observers. Called on connect and whenever `lang`
   *  mutates (via #langObserver). The workspace is the resolveLang scope, so
   *  forwarding is what makes <docen-document lang> reach child components
   *  across the shadow boundary. */
  #syncLang(): void {
    const workspace = this.shadowRoot?.querySelector("docen-workspace");
    const lang = this.lang;
    if (lang) workspace?.setAttribute("lang", lang);
    else workspace?.removeAttribute("lang");
    notifyLocaleChange();
  }

  /** The caret's proofing language (the textStyle mark's w:lang fields).
   *  Runs without an explicit mark show the default proofing language —
   *  Word mirrors the editing language implied by the UI locale here. */
  #caretLanguage(): { value: string; noProof: boolean } {
    const editor = this.editor;
    const mark = editor?.state.selection.$from.marks().find((m) => m.type.name === "textStyle");
    const language = mark?.attrs.language as { value?: string } | undefined;
    const fallback = (document.documentElement.lang || "en").startsWith("zh") ? "zh-CN" : "en-US";
    return { value: language?.value || fallback, noProof: mark?.attrs.noProof === true };
  }

  /** Status-bar language item / Review → Language — open the dialog prefilled
   *  from the caret's current proofing language. */
  readonly #onLanguageOpen = (): void => {
    const dialog = this.shadowRoot?.querySelector("docen-language-dialog") as unknown as {
      show(tag: string | null, noProof?: boolean): void;
    } | null;
    const { value, noProof } = this.#caretLanguage();
    dialog?.show(value || null, noProof);
  };

  /** Mirror the caret's proofing language into the status bar (Word shows the
   *  selection's language there). */
  #syncStatusLanguage(): void {
    this.shadowRoot
      ?.querySelector("docen-status-bar")
      ?.setAttribute("language", proofingLanguageName(this.#caretLanguage().value));
  }

  /** Options dialog 确定 — commit the UI language + theme + the document
   *  settings. */
  readonly #onOptionsOk = (event: Event): void => {
    const {
      lang,
      theme,
      spellcheck,
      markdown,
      document: docSettings,
    } = (
      event as CustomEvent<{
        lang?: string;
        theme?: string;
        spellcheck?: boolean;
        markdown?: boolean;
        document?: {
          defaultTabStop?: number;
          updateFields?: boolean;
          protection?: string;
          compatVersion?: number;
        };
      }>
    ).detail ?? {};
    if (lang && this.getAttribute("lang") !== lang) {
      this.setAttribute("lang", lang);
      this.#emitLangChange(lang);
    }
    if (theme && this.getAttribute("theme") !== theme) {
      this.setAttribute("theme", theme);
      this.#emitThemeChange(theme);
    }
    if (typeof spellcheck === "boolean") this.#spelling.setEnabled(spellcheck);
    if (typeof markdown === "boolean") {
      this.#markdown = markdown;
      // No transaction rides an options commit — re-stamp the ribbon toggle.
      this.#syncFormatButtons();
    }
    if (docSettings) this.#applyDocumentSettings(docSettings);
  };

  /** Options → Document commit: fold the dialog's values into
   *  documentExtras.settings (the same channel every settings toggle uses) and
   *  re-derive editability. The tab stop rides the layout projection, so a
   *  change needs the transaction; a no-change OK skips it to avoid planting
   *  an undo step. */
  #applyDocumentSettings(d: {
    defaultTabStop?: number;
    updateFields?: boolean;
    protection?: string;
    compatVersion?: number;
  }): void {
    const editor = this.editor;
    if (!editor) return;
    const prev = this.#documentSettings();
    const prevTab = typeof prev.defaultTabStop === "number" ? prev.defaultTabStop : undefined;
    const prevProtection = (prev.documentProtection as { edit?: string } | undefined)?.edit;
    const prevCompat = (prev.compatibility as { version?: number } | undefined)?.version;
    // Empty tab input = untouched (undefined survives the round-trip compare).
    const tabTwip =
      d.defaultTabStop != null ? convertMillimetersToTwip(d.defaultTabStop * 10) : prevTab;
    if (
      tabTwip !== prevTab ||
      d.updateFields !== (prev.updateFields === true) ||
      d.protection !== (prevProtection ?? "none") ||
      d.compatVersion !== (prevCompat ?? 15)
    ) {
      const attrs = (editor.state.doc.attrs ?? {}) as { documentExtras?: Record<string, unknown> };
      const extras = attrs.documentExtras ?? {};
      const settings: Record<string, unknown> = { ...prev };
      if (tabTwip != null) settings.defaultTabStop = tabTwip;
      if (d.updateFields) settings.updateFields = true;
      else delete settings.updateFields;
      if (d.protection === "none") delete settings.documentProtection;
      else settings.documentProtection = { edit: d.protection };
      settings.compatibility = {
        ...(prev.compatibility as object | undefined),
        version: d.compatVersion,
      };
      editor.view.dispatch(
        editor.state.tr.setDocAttribute("documentExtras", { ...extras, settings }),
      );
    }
    // Protection folds into #syncEditable's formula; a tracked-changes
    // restriction additionally forces revision tracking on (Word "start
    // enforcement" behavior).
    this.#docProtected = d.protection === "readOnly";
    if (d.protection === "trackedChanges") editor.commands["track-changes"](true);
    this.#syncEditable();
  }

  /** References → footnotes group launcher: the Word Footnote and Endnote
   *  dialog, prefilled from documentExtras.settings (Word's defaults for
   *  absent fields: footnotes 1,2,3 at page bottom; endnotes i,ii,iii at
   *  section end). */
  #openNoteSettings(): void {
    const s = this.#documentSettings();
    const fn = (s.footnoteProperties ?? {}) as Record<string, unknown>;
    const en = (s.endnoteProperties ?? {}) as Record<string, unknown>;
    const start = (v: unknown): number => (typeof v === "number" && v >= 1 ? v : 1);
    (
      this.shadowRoot?.querySelector("docen-note-settings-dialog") as {
        show(values?: {
          footnote?: Partial<NoteKindSettings>;
          endnote?: Partial<NoteKindSettings>;
        }): void;
      } | null
    )?.show({
      footnote: {
        pos: fn.pos === "beneathText" ? "beneathText" : "pageBottom",
        numFmt: typeof fn.numFmt === "string" ? fn.numFmt : "decimal",
        numStart: start(fn.numStart),
        numRestart:
          fn.numRestart === "eachSect" || fn.numRestart === "eachPage"
            ? fn.numRestart
            : "continuous",
      },
      endnote: {
        pos: en.pos === "docEnd" ? "docEnd" : "sectEnd",
        numFmt: typeof en.numFmt === "string" ? en.numFmt : "lowerRoman",
        numStart: start(en.numStart),
        numRestart:
          en.numRestart === "eachSect" || en.numRestart === "eachPage"
            ? en.numRestart
            : "continuous",
      },
    });
  }

  /** The footnote/endnote dialog's OK — fold both kinds into
   *  documentExtras.settings (w:footnotePr/w:endnotePr on export). The canvas
   *  paints Word's default ordinal formats only, so these ride the export
   *  path like the Options dialog's compatibility version; fields the dialog
   *  doesn't own (format, footnotes/endnotes separators) survive the fold. A
   *  no-change OK skips the transaction (no undo step). */
  readonly onNoteSettingsOk = (event: Event): void => {
    const v = (event as CustomEvent<NoteSettingsValues | undefined>).detail;
    if (!v) return;
    const prev = this.#documentSettings();
    const prevFn = prev.footnoteProperties as Record<string, unknown> | undefined;
    const prevEn = prev.endnoteProperties as Record<string, unknown> | undefined;
    // Only the four fields the dialog owns decide "changed" — parsed
    // documents may carry extra fields (format, separators) that must not
    // force a dispatch nor get dropped.
    const fnChanged =
      !prevFn ||
      prevFn.pos !== v.footnote.pos ||
      prevFn.numFmt !== v.footnote.numFmt ||
      prevFn.numStart !== v.footnote.numStart ||
      prevFn.numRestart !== v.footnote.numRestart;
    const enChanged =
      !prevEn ||
      prevEn.pos !== v.endnote.pos ||
      prevEn.numFmt !== v.endnote.numFmt ||
      prevEn.numStart !== v.endnote.numStart ||
      prevEn.numRestart !== v.endnote.numRestart;
    if (!fnChanged && !enChanged) return;
    const editor = this.editor;
    if (!editor) return;
    const attrs = (editor.state.doc.attrs ?? {}) as { documentExtras?: Record<string, unknown> };
    const extras = attrs.documentExtras ?? {};
    const settings: Record<string, unknown> = { ...prev };
    if (fnChanged) settings.footnoteProperties = { ...prevFn, ...v.footnote };
    if (enChanged) settings.endnoteProperties = { ...prevEn, ...v.endnote };
    editor.view.dispatch(
      editor.state.tr.setDocAttribute("documentExtras", { ...extras, settings }),
    );
  };

  /** Notify external listeners (framework wrappers like @docen/vue) when the
   *  locale changes from inside the host — status-bar toggle or Options OK.
   *  External `lang` writes (e.g. a Vue prop) set the attribute directly and
   *  don't route through here, so there's no echo cycle. */
  #emitLangChange(lang: string): void {
    this.dispatchEvent(
      new CustomEvent("docen:lang-change", { bubbles: true, composed: true, detail: { lang } }),
    );
  }

  /** Notify external listeners (framework wrappers like @docen/vue) when the
   *  theme changes from inside the host — Options OK. External `theme` writes
   *  (e.g. a Vue prop) set the attribute directly and don't route through
   *  here, so there's no echo cycle. */
  #emitThemeChange(theme: string): void {
    this.dispatchEvent(
      new CustomEvent("docen:theme-change", { bubbles: true, composed: true, detail: { theme } }),
    );
  }

  /** Open the OS file picker. The accept filter on the input element covers
   *  .docx/.md/.markdown; #onFileChange routes the chosen file by extension
   *  via open(). */
  #pickFile(): void {
    this.#fileInput?.click();
  }

  readonly #onFileChange = (event: Event): void => {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    // Reset so picking the same file twice still fires `change`.
    input.value = "";
    if (!file) return;
    void this.open(file);
  };

  /** Insert the picked image as a data URL. Width/height are left unset — the
   *  canvas renders the natural size, and prepareImages fills them on DOCX
   *  export. */
  readonly #onImageChange = (event: Event): void => {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    input.value = "";
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (): void => {
      // readAsDataURL always yields a string — the guard narrows the union.
      if (typeof reader.result !== "string") return;
      const src = reader.result;
      // Natural size → attrs, clamped to the content width (Word inserts at
      // natural size but never wider than the frame, keeping the aspect).
      // Without explicit dimensions renderDocx falls back to a flat 400×300,
      // which distorts every non-default-shaped picture.
      const img = new Image();
      img.onload = (): void => {
        this.#bridge?.focus();
        const contentW = this.#flow?.contentWidthPx ?? 620;
        const scale = Math.min(1, contentW / Math.max(1, img.naturalWidth));
        (this.#bridge?.activeEditor() ?? this.editor)?.commands.insertContent({
          type: "image",
          attrs: {
            src,
            width: Math.round(img.naturalWidth * scale),
            height: Math.round(img.naturalHeight * scale),
          },
        });
      };
      img.src = src;
    };
    reader.readAsDataURL(file);
  };

  /** Swap the selected image's source for the picked file (Change Picture):
   *  the frame keeps its size, the crop resets — the command side owns both. */
  readonly #onPictureChange = (event: Event): void => {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    input.value = "";
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (): void => {
      if (typeof reader.result !== "string") return;
      this.#bridge?.focus();
      (this.#bridge?.activeEditor() ?? this.editor)?.commands["change-picture"](reader.result);
    };
    reader.readAsDataURL(file);
  };

  /** Save the document in the given format via the native Save As dialog
   *  (showSaveFilePicker) when available so the user picks the location and name;
   *  falls back to a plain download otherwise. The header filename is updated to
   *  match the saved name. */
  async #saveAs(format: "docx" | "markdown" = "docx"): Promise<void> {
    const cfg = SAVE_FORMATS[format];
    // saveDOCX returns a buffer; Markdown returns a string.
    const data = format === "docx" ? await this.saveDOCX() : this.saveMarkdown();
    await this.#saveBlob(data as BlobPart, cfg, true);
  }

  /** Write a finished blob out through the File System Access picker (adopting
   *  the picked name as the filename when `adoptName`), falling back to a
   *  plain download where the picker doesn't exist. `adoptName` is false for
   *  format exports (PDF) — saving a copy doesn't rename the document. */
  async #saveBlob(
    data: BlobPart,
    cfg: { description: string; mime: string; ext: string },
    adoptName: boolean,
  ): Promise<void> {
    const blob = new Blob([data], { type: cfg.mime });
    // Re-stamp the extension so a .docx opened then saved as Markdown does not
    // keep its .docx name.
    const baseName = (this.getAttribute("filename")?.trim() || t("header.doc-name", this)).replace(
      /\.(docx|md|markdown|txt)$/i,
      "",
    );
    const suggestedName = baseName + cfg.ext;
    const picker = (
      window as unknown as {
        showSaveFilePicker?: (opts: {
          suggestedName?: string;
          types?: Array<{ description?: string; accept: Record<string, string[]> }>;
        }) => Promise<{
          name: string;
          createWritable: () => Promise<{
            write: (data: Blob | BufferSource | string) => Promise<void>;
            close: () => Promise<void>;
          }>;
        }>;
      }
    ).showSaveFilePicker;
    if (picker) {
      try {
        const handle = await picker({
          suggestedName,
          types: [{ description: cfg.description, accept: { [cfg.mime]: [cfg.ext] } }],
        });
        const writable = await handle.createWritable();
        await writable.write(blob);
        await writable.close();
        if (adoptName) {
          this.setAttribute("filename", handle.name);
          this.#renderChrome();
        }
        return;
      } catch {
        // The user cancelled the picker (AbortError) or it was blocked — do NOT
        // fall back to a download, which would save despite the cancel. The
        // download fallback below only covers browsers without the picker.
        return;
      }
    }
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = suggestedName;
    a.click();
    URL.revokeObjectURL(url);
  }

  /** Export as PDF (filename menu → Export as PDF): the paginated print
   *  snapshots flatten into a PDF blob. Same view round-trip as #print — a
   *  non-print view re-projects into print shape for the snapshot, then falls
   *  back. The export never renames the document. */
  async #saveAsPdf(): Promise<void> {
    const json = this.getJSON();
    const mode = this.#viewMode();
    let shots: { width: number; height: number; url: string }[] = [];
    try {
      if (mode !== "print") {
        this.#stage?.setViewMode("print");
        this.#renderDoc(json);
      }
      shots = (await this.#stage?.printSnapshots()) ?? [];
    } finally {
      if (mode !== "print") {
        this.#stage?.setViewMode(mode);
        this.#renderDoc(this.getJSON());
      }
    }
    if (shots.length === 0) return;
    const blob = await pagesToPdf(shots);
    await this.#saveBlob(blob, SAVE_FORMATS.pdf, false);
  }

  /** Filename menu → Share: the Web Share sheet where the platform has one
   *  (title only — the document body is not uploaded); otherwise copy the
   *  document URL (Word for the web's share = share a link). */
  async #share(): Promise<void> {
    const title = this.getAttribute("filename") ?? t("header.doc-name", this);
    const nav = navigator as Navigator & { share?: (data: ShareData) => Promise<void> };
    if (typeof nav.share === "function") {
      try {
        await nav.share({ title });
        return;
      } catch {
        return; // the user dismissed the sheet (AbortError)
      }
    }
    try {
      await navigator.clipboard.writeText(location.href);
    } catch {
      // Clipboard denied — nothing else to offer.
    }
  }

  /** Filename menu → Close: end the editing session. A host takes over via
   *  docen:close; otherwise the document resets to a blank slate (Word's Close
   *  closes the window — the browser element's equivalent). Unsaved work is
   *  confirmed away — there is no dirty-save model to offer. */
  #closeDocument(): void {
    if (this.#emitCancelable("docen:close")) return;
    if (this.#jsonDirty && !window.confirm(t("close.confirm", this))) return;
    this.setAttribute("filename", t("header.doc-name", this));
    this.#renderChrome();
    this.setJSON({ type: "doc", content: [{ type: "paragraph" }] });
  }

  /** The Document Inspector's scan: comment cards in documentExtras and the
   *  distinct revision records (w:ins/w:del ids) in the doc. */
  #inspectFindings(): { comments: number; revisions: number } {
    const comments = (
      (this.editor?.state.doc.attrs ?? {}) as {
        documentExtras?: { comments?: unknown[] };
      }
    ).documentExtras?.comments?.length;
    const ids = new Set<string>();
    this.editor?.state.doc.descendants((node) => {
      if (!node.isText) return true;
      for (const mark of node.marks) {
        const name = mark.type.name;
        if (name === "insertion" || name === "deletion") {
          ids.add(`${name}:${String((mark.attrs as { id?: unknown }).id)}`);
        }
      }
      return true;
    });
    return { comments: comments ?? 0, revisions: ids.size };
  }

  /** Filename menu → Inspect Document (Word's 检查问题): scan, then show the
   *  findings dialog; its removal buttons come back as events (#onInspect). */
  #inspectDocument(): void {
    const dialog = this.shadowRoot?.querySelector("docen-inspect-dialog") as unknown as {
      setAttribute(name: string, value: string): void;
      show(): void;
    } | null;
    if (!dialog) return;
    dialog.setAttribute("findings", JSON.stringify(this.#inspectFindings()));
    dialog.show();
  }

  /** The inspector dialog's removal buttons — clear comments / accept all
   *  revisions, then re-hand the scan so the counts fall to zero in place. */
  readonly #onInspect = (event: Event): void => {
    if (event.type === "inspect:clear-comments") {
      this.#comments.deleteAllComments();
    } else if (event.type === "inspect:accept-revisions") {
      const commands = this.editor?.commands;
      if (commands)
        (commands as unknown as Record<string, () => unknown>)["accept-all-changes"]?.();
    }
    const dialog = this.shadowRoot?.querySelector("docen-inspect-dialog");
    dialog?.setAttribute("findings", JSON.stringify(this.#inspectFindings()));
  };

  /** Print only the document pages — never the ribbon/chrome. Each page
   *  canvas rasterizes into a hidden print-only iframe (one image per page at
   *  the page's true paper size, @page margin 0), so the browser's print
   *  dialog receives exactly the paginated document, like Word's print
   *  output. */
  async #print(): Promise<void> {
    const json = this.getJSON();
    // Printing always outputs the paginated Print Layout pages (Word prints
    // the paper document whatever the view) — a continuous view re-projects
    // into print shape for the snapshot, then falls back.
    const mode = this.#viewMode();
    let shots: { width: number; height: number; url: string }[] = [];
    try {
      if (mode !== "print") {
        this.#stage?.setViewMode("print");
        this.#renderDoc(json);
      }
      shots = (await this.#stage?.printSnapshots()) ?? [];
    } finally {
      if (mode !== "print") {
        this.#stage?.setViewMode(mode);
        this.#renderDoc(this.getJSON());
      }
    }
    if (shots.length === 0) return;
    const first = shots[0]!;
    const frame = document.createElement("iframe");
    Object.assign(frame.style, {
      position: "fixed",
      right: "0",
      bottom: "0",
      width: "0",
      height: "0",
      border: "0",
    });
    document.body.append(frame);
    const doc = frame.contentDocument!;
    doc.open();
    doc.write(`<!doctype html><html><head><title>${this.getAttribute("filename") ?? "Document"}</title><style>
      @page { size: ${first.width / 96}in ${first.height / 96}in; margin: 0; }
      html, body { margin: 0; }
      img { display: block; width: 100%; }
      .pg { page-break-after: always; break-after: page; }
      .pg:last-child { page-break-after: auto; break-after: auto; }
    </style></head><body>`);
    for (const s of shots) doc.write(`<div class="pg"><img src="${s.url}"></div>`);
    doc.write("</body></html>");
    doc.close();
    frame.onload = () => {
      const win = frame.contentWindow;
      if (!win) return;
      const cleanup = (): void => frame.remove();
      win.addEventListener("afterprint", cleanup, { once: true });
      win.focus();
      win.print();
      // afterprint can lag behind the dialog closing — sweep after a grace.
      setTimeout(cleanup, 30_000);
    };
  }

  /** Common load path for openDOCX/openMarkdown: adopt a filename, replace the
   *  whole doc node. The #loadDoc wake-up transaction re-renders the canvas
   *  through the bridge. A doc without sectionProperties (parseMarkdown
   *  output, hand-built JSON) lacks the document-level defaults too — doc
   *  styles, page geometry, docGrid — so every heading renders as plain body
   *  text. Normalize on the way in, same gate as setJSON: a parseDOCX payload
   *  carries its own styles/section properties and is left untouched
   *  (normalizeDocument keeps existing attrs keys). */
  #applyOpenedJSON(json: JSONContent, filename?: string): void {
    if (filename) this.setAttribute("filename", filename);
    if (!(json.attrs as { sectionProperties?: unknown } | undefined)?.sectionProperties) {
      json = normalizeDocument(json);
    }
    this.#loadDoc(json);
  }

  /** Load a file into the editor, auto-detecting its format from the extension
   *  (.docx → DOCX, .md/.markdown → Markdown). This is the single entry point
   *  the filename-menu "Open…" uses; openDOCX/openMarkdown remain for when the
   *  caller already knows the format (e.g. loading a server-fetched docx buffer
   *  that has no filename). Throws on an unrecognized extension. */
  async open(file: File): Promise<void> {
    const format = detectOpenFormat(file);
    if (format === "docx") return this.openDOCX(file);
    return this.openMarkdown(file);
  }

  /** Load a .docx into the editor from a File or a buffer (ArrayBuffer /
   *  Uint8Array). A File also adopts its name as the filename; a bare buffer
   *  carries no name. parseDOCX is async: a File is passed
   *  through whole and its bytes are read inside the parse. While loading, an
   *  "Opening <name>" veil covers the canvas (Office shows the same message
   *  for a slow open) and the scroller stays frozen until the document is
   *  ready. */
  async openDOCX(input: File | ArrayBuffer | Uint8Array): Promise<void> {
    const name = input instanceof File ? input.name : undefined;
    this.#setProgress(t("status.opening", this).replace("{name}", name ?? "DOCX"));
    try {
      // parseDOCX blocks the main thread (File read included) — yield two
      // frames so the veil paints before the freeze (the bar's sweep is
      // compositor-driven and keeps moving through it).
      await this.#nextFrame();
      const json = await parseDOCX(input);
      this.#applyOpenedJSON(json, name);
      await this.#nextFrame();
      this.#setProgress();
    } catch (err) {
      this.#setProgress();
      throw err;
    }
  }

  /** Load a Markdown file/string into the editor. A File adopts its name as the
   *  filename; a bare string carries no name. */
  async openMarkdown(input: File | string): Promise<void> {
    const name = typeof input === "string" ? undefined : input.name;
    this.#setProgress(t("status.opening", this).replace("{name}", name ?? "Markdown"));
    try {
      const text = typeof input === "string" ? input : await input.text();
      await this.#nextFrame();
      this.#applyOpenedJSON(parseMarkdown(text), name);
      await this.#nextFrame();
      this.#setProgress();
    } catch (err) {
      this.#setProgress();
      throw err;
    }
  }

  /** Open progress on the canvas veil — a label + indeterminate Fluent
   *  progress bar centered over the document area (Word centers its opening
   *  spinner the same way). Byte reads are a sliver of the load and parse/
   *  layout report nothing, so the bar never fakes a percentage. Clearing
   *  hides the veil. */
  #setProgress(label?: string): void {
    const root = this.shadowRoot;
    const veil = root?.querySelector<HTMLElement>(".load-veil");
    if (!veil || !root) return;
    if (label == null) {
      veil.hidden = true;
      return;
    }
    const labelEl = root.querySelector<HTMLElement>(".load-veil .load-label");
    if (!labelEl) return;
    veil.hidden = false;
    labelEl.textContent = label;
  }

  /** Two rAFs — enough for the current progress state to paint before a
   *  synchronous block (parseDOCX) freezes the frame. */
  #nextFrame(): Promise<void> {
    return new Promise((resolve) =>
      requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
    );
  }

  /** Serialize the current document to a DOCX buffer. */
  async saveDOCX(): Promise<Uint8Array> {
    return generateDOCX<"uint8array">(this.getJSON(), {
      packer: { type: "uint8array" },
    });
  }

  /** Serialize the current document to a Markdown string. */
  saveMarkdown(): string {
    return generateMarkdown(this.getJSON());
  }

  /** Current document as Tiptap JSON. Exits an active story first so public
   *  serialization always includes the latest header/footer content. Cached —
   *  recomputed only after a doc change (see #onTransaction). */
  getJSON(): JSONContent {
    this.#bridge?.exitStory();
    const editor = this.editor;
    if (!editor) return { type: "doc", content: [] };
    if (this.#jsonDirty || this.#cachedJSON === undefined) {
      this.#cachedJSON = editor.getJSON();
      this.#jsonDirty = false;
    }
    return this.#cachedJSON;
  }

  /** Replace the document with Tiptap JSON. */
  setJSON(json: JSONContent): void {
    // A hand-built JSON (not from parseDOCX) lacks office-open's document-level
    // schema defaults — doc.attrs.styles (docDefaults body font/size/spacing)
    // and doc.attrs.sectionProperties (page size/margins/docGrid linePitch).
    // Without them the document has no body font, no page geometry, and no grid
    // for snapToGrid to pitch against. Normalize once on the way in; a doc that
    // already carries sectionProperties (a parseDOCX/getJSON round-trip) is a
    // no-op (normalizeDocument shallow-merges user attrs over defaults).
    if (!(json.attrs as { sectionProperties?: unknown } | undefined)?.sectionProperties) {
      json = normalizeDocument(json);
    }
    this.#loadDoc(json);
    this.#renderChrome();
  }

  /** Replace the whole doc node (content + doc-level attrs) via a fresh
   *  EditorState. Tiptap's setContent only swaps content and drops doc-level
   *  attrs; this carries them (styles/core/sectionProperties). updateState
   *  bypasses appendTransaction/onTransaction, so extensions that react to doc
   *  changes wouldn't wake — dispatch a docChanged tr (re-stamp the first
   *  block's attrs, a no-op visually) to trigger them: Outline re-reports the
   *  anchor list, and the bridge's raf-merged onDoc re-renders the canvas. */
  #loadDoc(doc: JSONContent): void {
    if (this.#bridge?.storyKind() != null) this.#bridge.exitStory();
    const editor = this.editor;
    if (!editor) return;
    // New document — invalidate the JSON cache.
    this.#jsonDirty = true;
    editor.view.updateState(
      EditorState.create({ doc: editor.schema.nodeFromJSON(doc), plugins: editor.state.plugins }),
    );
    // NOTE: no isDestroyed guard — the viewless editor's `isDestroyed` getter
    // defaults to true (it reads editorView, which element:null never sets).
    // updateState bypasses appendTransaction, so extensions that react to doc
    // changes wouldn't wake. Dispatch a docChanged tr to fire them. The tr
    // re-stamps the LAST leaf block's OWN attrs — a true no-op (same node,
    // same attrs) — so nothing is clobbered.
    const state = editor.state;
    // Last textblock/leaf block (deepest, rightmost) for the re-stamp — found
    // by descending the rightmost-child chain (O(depth)) instead of a full
    // nodesBetween scan (O(n)).
    const last = this.#lastMarkupTarget(state.doc);
    if (last) {
      // addToHistory:false — this re-stamp is an intentional no-op (same node,
      // same attrs) whose sole purpose is to fire appendTransaction (updateState
      // bypasses it). Left in history, it plants a no-op undo entry at the stack
      // bottom (undo returns true but changes nothing); excluding it keeps the
      // undo stack clean after load.
      editor.view.dispatch(
        state.tr.setNodeMarkup(last.pos, undefined, last.attrs).setMeta("addToHistory", false),
      );
    } else {
      // An empty document has no markup target — render directly.
      this.#renderDoc(editor.getJSON());
    }
    // The style-set gallery's "document default" restores the styles model the
    // document loaded with — captured at this load boundary (state settled),
    // never per layout, or the preset commands' own re-renders would overwrite
    // the snapshot and the restore would replay the current state.
    this.#snapshotStyles();
    // Document settings ride documentExtras.settings — re-read the protection
    // at this load boundary (a previous document's state must not leak), then
    // re-derive editability. Word also forces revision tracking on when a
    // document opens under a tracked-changes restriction.
    const settings = this.#documentSettings();
    const protection = (settings.documentProtection as { edit?: string } | undefined)?.edit;
    this.#docProtected = protection === "readOnly";
    if (protection === "trackedChanges") {
      editor.commands["track-changes"](true);
    }
    // w:updateFields — Word updates fields when the document opens. Arm the
    // flag here; the first completed render consumes it (fresh page map).
    if (settings.updateFields === true) this.#updateFieldsOnOpen = true;
    this.#syncEditable();
  }

  /** The open document's settings.xml slice, as stored in
   *  doc.attrs.documentExtras.settings (the toggleSectionFlag channel). */
  #documentSettings(): Record<string, unknown> {
    const attrs = (this.editor?.state.doc.attrs ?? {}) as {
      documentExtras?: { settings?: Record<string, unknown> };
    };
    return attrs.documentExtras?.settings ?? {};
  }

  /** Last textblock/leaf block (deepest, rightmost) for the #loadDoc re-stamp
   *  hack — the re-stamp target that fires the extension wake-up. Runs only on
   *  load (setJSON/openDOCX), not per edit, so the walk cost is amortized over
   *  the load itself. */
  #lastMarkupTarget(doc: import("@tiptap/pm/model").Node): {
    pos: number;
    attrs: Record<string, unknown>;
  } | null {
    let last: { pos: number; attrs: Record<string, unknown> } | null = null;
    doc.nodesBetween(0, doc.content.size, (node, pos) => {
      if (node.isText) return;
      if (node.isTextblock || node.isLeaf) {
        last = { pos, attrs: node.attrs as Record<string, unknown> };
      }
      // Don't descend into textblocks (their text isn't a markup target).
      return node.isTextblock ? false : undefined;
    });
    return last;
  }

  /** The underlying Tiptap editor (for advanced, direct control). */
  getEditor(): Editor | undefined {
    return this.editor;
  }

  /** Force a full canvas re-render now. */
  repaginate(): void {
    const editor = this.editor;
    if (editor) this.#renderDoc(editor.getJSON());
  }

  // ── Task pane visibility (Office.addin.showAsTaskpane / hide equivalent) ──

  /** Show a task pane. No-op if already open. */
  showTaskpane(id: TaskPaneId): void {
    this.#setTaskpane(id, true);
  }

  /** Hide a task pane. No-op if already closed. */
  hideTaskpane(id: TaskPaneId): void {
    this.#setTaskpane(id, false);
  }

  /** Whether a task pane is currently open. Returns a boolean for convenience
   *  (callers want open/closed); the `docen:taskpane-visibility-change` event
   *  detail carries the string `VisibilityMode` to mirror `Office.VisibilityMode`. */
  getTaskpaneState(id: TaskPaneId): boolean {
    return !!this.#paneEl(id)?.open;
  }

  #paneEl(id: TaskPaneId): (HTMLElement & { open: boolean }) | null {
    // Panes are looked up by part, not position — several panes share the end
    // rail (properties + comments + clipboard + spelling).
    const part =
      id === "navigation"
        ? "nav-pane"
        : id === "comments"
          ? "comments-pane"
          : id === "clipboard"
            ? "clipboard-pane"
            : id === "proofing"
              ? "proofing-pane"
              : id === "revisions"
                ? "revisions-pane"
                : id === "styles"
                  ? "styles-pane"
                  : "props-pane";
    return this.shadowRoot?.querySelector(`docen-task-pane[part="${part}"]`) as
      | (HTMLElement & { open: boolean })
      | null;
  }

  /** Apply a visibility state and dispatch `docen:taskpane-visibility-change`
   *  when it flips. The detail carries `visibilityMode: "taskpane"|"hidden"` to
   *  mirror `Office.VisibilityMode`. Idempotent — no event when state is
   *  unchanged. Opening a pane dismisses its rail-mates (Word's task panes are
   *  mutually exclusive per side — Comments replaces Properties, never
   *  stacks with it). */
  #setTaskpane(id: TaskPaneId, open: boolean): void {
    const pane = this.#paneEl(id);
    if (!pane || pane.open === open) return;
    if (open) {
      const side = pane.getAttribute("position") ?? "start";
      for (const other of this.shadowRoot?.querySelectorAll("docen-task-pane[open]") ?? []) {
        if (other !== pane && (other.getAttribute("position") ?? "start") === side) {
          (other as HTMLElement & { open: boolean }).open = false;
        }
      }
    }
    pane.open = open;
    this.dispatchEvent(
      new CustomEvent("docen:taskpane-visibility-change", {
        bubbles: true,
        composed: true,
        detail: { id, visibilityMode: (open ? "taskpane" : "hidden") as VisibilityMode },
      }),
    );
  }

  // ── Zoom (method + event + getter; once `zoom` attr seeds #zoom) ──

  /** Apply a zoom level (percent, clamped 10–500). Idempotent; dispatches
   *  `docen:zoom-change` on a real change (mirrors `Office.Document.zoom.set`). */
  setZoom(pct: number): void {
    this.#setZoom(pct);
  }

  /** Current zoom level (percent). */
  getZoom(): number {
    return this.#zoom;
  }

  // ── Formatting marks (method + event; boolean `show-marks` attribute) ──

  /** Toggle editing/formatting marks on or off. Idempotent; dispatches
   *  `docen:marks-change`. The boolean `show-marks` attribute is the source of
   *  truth; the stage paints the ↵/→/· marks and break rows from it. */
  setShowMarks(on: boolean): void {
    if (this.hasAttribute("show-marks") === on) return;
    this.toggleAttribute("show-marks", on);
    this.#stage?.setShowMarks(on);
    // Marks toggling rides no transaction — re-stamp the ribbon lit state.
    this.#syncFormatButtons();
    this.dispatchEvent(
      new CustomEvent("docen:marks-change", {
        bubbles: true,
        composed: true,
        detail: { showMarks: on },
      }),
    );
  }

  /** Whether editing/formatting marks are currently shown. */
  getShowMarks(): boolean {
    return this.hasAttribute("show-marks");
  }
}

export default DocenDocument;
