// The presentation element's static chrome: the shadow-root stylesheet and
// template. Mirrors the document chrome's shape — a <docen-workspace> shell
// with the thumbnails panel in the start pane and the slide surface in the
// default slot.

import { css, html, ref } from "@microsoft/fast-element";

import { ribbonLayoutStyles } from "../ui/components/ribbon/layout-styles";

/** Escape a host-supplied string for safe interpolation into innerHTML. The
 *  `filename` attribute comes from a user-selected File.name, which can
 *  contain markup — without escaping it flows into #renderHeader's template
 *  and executes. */
export const escapeHtml = (s: string): string =>
  s.replace(/[&<>"']/g, (c) =>
    c === "&" ? "&amp;" : c === "<" ? "&lt;" : c === ">" ? "&gt;" : c === '"' ? "&quot;" : "&#39;",
  );

export const presentationStyles = css`
  ${ribbonLayoutStyles}
  :host {
    display: flex;
    flex-direction: column;
    height: 100%;
  }
  /* The thumbnails rail (PowerPoint's slide panel): a fixed column of small
     deck previews; hidden until a deck opens. The selection frame is an
     absolutely positioned sibling of the thumbnail canvas — the canvas is
     one Leafer surface for the whole deck, so the frame moves by transform. */
  .slides-panel {
    width: 188px;
    overflow-y: auto;
    overscroll-behavior: contain;
    background: var(--docen-color-bg, #fff);
    border-inline-end: 1px solid var(--docen-color-divider, #e1e1e1);
  }
  .slides-panel[hidden] {
    display: none;
  }
  .thumb-strip {
    position: relative;
    margin: 12px auto;
    width: fit-content;
  }
  .thumb-stage canvas {
    display: block;
    cursor: pointer;
  }
  .thumb-selection {
    position: absolute;
    inset-inline: 0;
    top: 0;
    height: 0;
    border: 2px solid var(--docen-color-accent, #0f6cbd);
    pointer-events: none;
    box-sizing: border-box;
  }
  /* The slide surface — document-area is the scroll container; this wrapper
     centers the Leafer stage like the document's page column. It anchors the
     selection overlay (position:relative), so the slide-top gap is a margin:
     an absolutely positioned child measures from the padding box edge. */
  .docen-canvas {
    position: relative;
    width: fit-content;
    margin: 32px auto 0;
  }
  .stage canvas {
    display: block;
  }
  /* The drawing gridlines: a non-interactive checker over the whole slide
     strip, sized per-zoom from the host (PowerPoint's 0.5" grid). */
  .gridlines {
    position: absolute;
    inset: 0;
    z-index: 2;
    pointer-events: none;
    background-image:
      linear-gradient(to right, rgba(102, 102, 102, 0.28) 1px, transparent 1px),
      linear-gradient(to bottom, rgba(102, 102, 102, 0.28) 1px, transparent 1px);
  }
  .gridlines[hidden] {
    display: none;
  }
  /* The in-place shape text editor: a bare textarea floating over the shape
     (same layer as the selection overlay), framed like it so the edit reads
     as belonging to the shape. The projection member supplies the real
     insets/face per shape — these are the bare-box fallbacks. The canvas
     remains the visual surface; the textarea is a transparent caret bridge so
     DOM and Leafer cannot paint two different font engines over each other. */
  .shape-text-editor {
    position: absolute;
    z-index: 6;
    box-sizing: border-box;
    margin: 0;
    padding: 4.8px 9.6px;
    background: transparent;
    box-shadow: inset 0 0 0 1.5px #2b7cd3;
    outline: none;
    resize: none;
    overflow: hidden;
    color: transparent;
    font-family: inherit;
    line-height: normal;
    white-space: pre-wrap;
  }
  .shape-text-editor::selection {
    background: rgba(43, 124, 211, 0.22);
  }
  /* A table cell edit follows the DOCX input model: the canvas remains the
     visual table and the textarea is only the keyboard/IME bridge. Keeping
     the text transparent prevents ghost-doubling over the projected text. */
  .table-cell-editor {
    background: transparent;
    border: 0;
    box-shadow: none;
    color: transparent;
    user-select: text;
  }
  .table-cell-editor::selection {
    background: transparent;
  }
  /* The native caret stays in the textarea; the visible band is drawn above the
     canvas because the bridge text itself is transparent. */
  .table-text-selection {
    position: absolute;
    z-index: 5;
    pointer-events: none;
    background: rgba(43, 124, 211, 0.22);
  }
  /* The speaker-notes pane (PowerPoint's notes window): centered under the
     slide strip inside the same scroll area, so it follows the visible
     slide. The textarea holds the plain-notes session. */
  .notes-pane {
    width: fit-content;
    margin: 20px auto 40px;
  }
  .notes-pane textarea {
    display: block;
    width: 480px;
    min-height: 96px;
    box-sizing: border-box;
    padding: 8px 12px;
    background: var(--docen-color-bg, #fff);
    border: 1px solid var(--docen-color-divider, #e1e1e1);
    border-radius: 4px;
    color: var(--docen-color-fg, #1b1b1b);
    font: inherit;
    resize: vertical;
  }
  .notes-pane textarea:focus {
    border-color: transparent;
    outline: 1.5px solid #2b7cd3;
  }
  /* The presenting state: every chrome surface steps aside, the slide strip
     fills the viewport on black, and the page gaps read as letterboxing. */
  docen-workspace.presenting {
    background: #000;
  }
  docen-workspace.presenting docen-title-bar,
  docen-workspace.presenting docen-ribbon,
  docen-workspace.presenting docen-status-bar,
  docen-workspace.presenting .slides-panel,
  docen-workspace.presenting .select-pane,
  docen-workspace.presenting .notes-pane {
    display: none !important;
  }
  docen-workspace.presenting docen-document-area {
    background: #000;
  }
  docen-workspace.presenting .docen-canvas {
    margin: 0 auto;
  }
  /* The selection pane (PowerPoint's Selection pane): the active slide's
     object list, one row per child with an eye toggle and a name. */
  .select-pane {
    width: 224px;
    display: flex;
    flex-direction: column;
    background: var(--docen-color-bg, #fff);
    border-inline-start: 1px solid var(--docen-color-divider, #e1e1e1);
  }
  .select-pane[hidden] {
    display: none;
  }
  .select-head {
    padding: 10px 12px 6px;
    font-size: 12px;
    font-weight: 600;
    color: var(--docen-color-fg-muted, #616161);
  }
  .select-list {
    overflow-y: auto;
    padding: 0 6px 12px;
  }
  .select-row {
    display: flex;
    align-items: center;
    gap: 6px;
    padding: 4px 6px;
    border-radius: 4px;
    cursor: pointer;
    font-size: 13px;
  }
  .select-row:hover {
    background: rgba(0, 0, 0, 0.05);
  }
  .select-row[data-active="true"] {
    background: var(--docen-color-accent-soft, #e8f0fe);
  }
  .select-row[data-hidden="true"] .select-name {
    opacity: 0.45;
    font-style: italic;
  }
  .select-name {
    flex: 1 1 auto;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  .select-eye {
    flex: 0 0 auto;
    border: none;
    background: none;
    cursor: pointer;
    padding: 2px 4px;
    font-size: 13px;
    line-height: 1;
    color: inherit;
  }
  .pane-actions {
    display: none;
    flex: 0 0 auto;
    gap: 2px;
  }
  .select-row:hover .pane-actions,
  .select-row:focus-within .pane-actions {
    display: flex;
  }
  .pane-actions button {
    width: 20px;
    height: 20px;
    padding: 0;
    border: none;
    border-radius: 3px;
    background: transparent;
    color: inherit;
    cursor: pointer;
    line-height: 1;
  }
  .pane-actions button:hover {
    background: rgba(0, 0, 0, 0.08);
  }
  .select-row:has(.animation-controls) {
    align-items: flex-start;
    flex-wrap: wrap;
    white-space: normal;
  }
  .animation-controls {
    flex: 1 1 100%;
    display: grid;
    gap: 5px;
    margin-top: 5px;
  }
  .animation-controls label {
    display: grid;
    grid-template-columns: 58px minmax(0, 1fr);
    align-items: center;
    gap: 6px;
    font-size: 11px;
    color: var(--docen-color-fg-muted, #616161);
  }
  .animation-controls input,
  .animation-controls select {
    min-width: 0;
    height: 24px;
    padding: 0 4px;
    border: 1px solid var(--docen-color-divider, #d9d9d9);
    border-radius: 3px;
    background: var(--docen-color-bg, #fff);
    color: inherit;
    font: inherit;
  }
  /* PowerPoint's Slide Sorter: large cards on a neutral surface; the native
     dialog keeps Escape/close semantics without inventing another view state. */
  dialog.slide-sorter {
    width: min(1100px, calc(100vw - 64px));
    height: min(760px, calc(100vh - 64px));
    padding: 0;
    border: 1px solid var(--docen-color-divider, #e1e1e1);
    border-radius: 8px;
    background: var(--docen-color-bg, #fff);
    color: inherit;
    box-shadow: 0 16px 48px rgba(0, 0, 0, 0.22);
  }
  .sorter-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    padding: 12px 16px;
    border-bottom: 1px solid var(--docen-color-divider, #e1e1e1);
  }
  .sorter-head button {
    width: 28px;
    height: 28px;
    border: none;
    border-radius: 4px;
    background: transparent;
    color: inherit;
    cursor: pointer;
    font-size: 18px;
    line-height: 1;
  }
  .sorter-grid {
    height: calc(100% - 53px);
    overflow: auto;
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(260px, 1fr));
    gap: 20px;
    padding: 20px;
    align-content: start;
  }
  .sorter-card {
    margin: 0;
    cursor: grab;
    border: 1px solid var(--docen-color-divider, #e1e1e1);
    border-radius: 6px;
    overflow: hidden;
    background: #fff;
    box-shadow: 0 2px 8px rgba(0, 0, 0, 0.08);
  }
  .sorter-card:active {
    cursor: grabbing;
  }
  .sorter-card canvas {
    display: block;
    width: 100%;
  }
  .sorter-card figcaption {
    padding: 8px 10px;
    font-size: 12px;
    text-align: center;
    color: var(--docen-color-fg-muted, #616161);
  }
  dialog.spell-dialog {
    width: min(440px, calc(100vw - 48px));
    padding: 0;
    border: 1px solid var(--docen-color-divider, #e1e1e1);
    border-radius: 8px;
    background: var(--docen-color-bg, #fff);
    color: inherit;
    box-shadow: 0 16px 48px rgba(0, 0, 0, 0.22);
  }
  .spell-head,
  .spell-nav {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    padding: 12px 16px;
  }
  .spell-head {
    border-bottom: 1px solid var(--docen-color-divider, #e1e1e1);
  }
  .spell-nav {
    border-top: 1px solid var(--docen-color-divider, #e1e1e1);
  }
  .spell-head button,
  .spell-actions button,
  .spell-suggestions button,
  .spell-nav button {
    border: 1px solid var(--docen-color-divider, #d1d1d1);
    border-radius: 4px;
    background: transparent;
    color: inherit;
    cursor: pointer;
    padding: 6px 10px;
  }
  .spell-head button {
    width: 28px;
    height: 28px;
    padding: 0;
    border: none;
    font-size: 18px;
  }
  .spell-body {
    display: flex;
    flex-direction: column;
    gap: 12px;
    min-height: 190px;
    padding: 16px;
  }
  .spell-counter {
    color: var(--docen-color-fg-muted, #616161);
    font-size: 12px;
  }
  .spell-word {
    color: #e81123;
    font-size: 22px;
    text-decoration: underline wavy #e81123;
    text-underline-offset: 4px;
  }
  .spell-section,
  .spell-clean {
    color: var(--docen-color-fg-muted, #616161);
  }
  .spell-suggestions,
  .spell-actions {
    display: flex;
    flex-direction: column;
    align-items: stretch;
    gap: 6px;
  }
  .spell-actions {
    flex-direction: row;
    flex-wrap: wrap;
    margin-top: auto;
  }
  dialog.show-setup {
    width: min(480px, calc(100vw - 48px));
    padding: 0;
    border: 1px solid var(--docen-color-divider, #e1e1e1);
    border-radius: 8px;
    background: var(--docen-color-bg, #fff);
    color: inherit;
    box-shadow: 0 16px 48px rgba(0, 0, 0, 0.22);
  }
  .setup-head,
  .setup-actions {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    padding: 12px 16px;
  }
  .setup-head {
    border-bottom: 1px solid var(--docen-color-divider, #e1e1e1);
  }
  .setup-head button {
    width: 28px;
    height: 28px;
    border: none;
    border-radius: 4px;
    background: transparent;
    color: inherit;
    cursor: pointer;
    font-size: 18px;
  }
  .setup-body {
    display: grid;
    gap: 14px;
    padding: 16px;
  }
  .setup-body fieldset {
    display: grid;
    gap: 8px;
    border: 1px solid var(--docen-color-divider, #e1e1e1);
    border-radius: 6px;
    margin: 0;
  }
  .setup-body legend,
  .setup-body label {
    color: inherit;
    font-size: 13px;
  }
  .setup-body .range input[type="number"] {
    width: 64px;
    padding: 4px 6px;
    border: 1px solid var(--docen-color-divider, #d1d1d1);
    border-radius: 4px;
    background: transparent;
    color: inherit;
  }
  .setup-actions button {
    min-width: 76px;
    padding: 6px 12px;
    border: 1px solid var(--docen-color-divider, #d1d1d1);
    border-radius: 4px;
    background: transparent;
    color: inherit;
    cursor: pointer;
  }
  dialog.insert-dialog {
    width: min(520px, calc(100vw - 48px));
    padding: 0;
    border: 1px solid var(--docen-color-divider, #e1e1e1);
    border-radius: 8px;
    background: var(--docen-color-bg, #fff);
    color: inherit;
    box-shadow: 0 16px 48px rgba(0, 0, 0, 0.22);
  }
  .dialog-head,
  .dialog-actions {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    padding: 12px 16px;
  }
  .dialog-head {
    border-bottom: 1px solid var(--docen-color-divider, #e1e1e1);
  }
  .dialog-head button,
  .dialog-actions button,
  .symbol-grid button {
    border: 1px solid var(--docen-color-divider, #d1d1d1);
    border-radius: 4px;
    background: transparent;
    color: inherit;
    cursor: pointer;
  }
  .dialog-head button {
    width: 28px;
    height: 28px;
    padding: 0;
    border: none;
    font-size: 18px;
  }
  .dialog-actions button,
  .symbol-grid button {
    padding: 6px 12px;
  }
  .dialog-body {
    padding: 16px;
    display: grid;
    gap: 14px;
  }
  .dialog-field {
    display: grid;
    gap: 5px;
    font-size: 13px;
  }
  .dialog-field input {
    min-width: 0;
    padding: 7px 9px;
    border: 1px solid var(--docen-color-divider, #d1d1d1);
    border-radius: 4px;
    background: transparent;
    color: inherit;
  }
  .object-source {
    display: grid;
    gap: 8px;
    padding: 10px 12px;
    border: 1px solid var(--docen-color-divider, #e1e1e1);
    border-radius: 4px;
    font-size: 13px;
  }
  .object-source legend {
    padding-inline: 4px;
    font-size: 12px;
    color: var(--docen-color-fg-muted, #616161);
  }
  .object-source label {
    display: flex;
    align-items: center;
    gap: 8px;
  }
  .hf-option {
    display: flex;
    align-items: center;
    gap: 8px;
    font-size: 13px;
  }
  .hf-option input {
    width: 16px;
    height: 16px;
    margin: 0;
    accent-color: var(--docen-color-primary, #2b579a);
  }
  .symbol-grid {
    display: grid;
    grid-template-columns: repeat(8, 1fr);
    gap: 5px;
  }
  .symbol-grid button {
    aspect-ratio: 1;
    padding: 0;
    font-size: 17px;
  }
  .theme-grid {
    display: grid;
    grid-template-columns: repeat(2, 1fr);
    gap: 10px;
  }
  .theme-card {
    display: grid;
    gap: 6px;
    justify-items: start;
    padding: 10px;
    border: 1px solid var(--docen-color-divider, #d1d1d1);
    border-radius: 6px;
    background: transparent;
    color: inherit;
    cursor: pointer;
    text-align: left;
  }
  .theme-card:hover {
    border-color: var(--docen-color-primary, #2b579a);
  }
  .theme-swatches {
    display: flex;
    gap: 3px;
  }
  .theme-swatches i {
    width: 16px;
    height: 16px;
    border-radius: 3px;
    border: 1px solid rgba(0, 0, 0, 0.12);
  }
  .theme-name {
    font-size: 13px;
    font-weight: 600;
  }
  .theme-fonts {
    font-size: 12px;
    opacity: 0.7;
  }
  .layout-grid {
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 8px;
  }
  .layout-card {
    padding: 10px 6px;
    border: 1px solid var(--docen-color-divider, #d1d1d1);
    border-radius: 6px;
    background: transparent;
    color: inherit;
    cursor: pointer;
    text-align: center;
    font-size: 12px;
  }
  .layout-card:hover {
    border-color: var(--docen-color-primary, #2b579a);
  }
  .layout-card.current {
    border-color: var(--docen-color-primary, #2b579a);
    color: var(--docen-color-primary, #2b579a);
    font-weight: 600;
  }
  dialog.comments-dialog {
    width: min(440px, calc(100vw - 48px));
    padding: 0;
    border: 1px solid var(--docen-color-divider, #e1e1e1);
    border-radius: 8px;
    background: var(--docen-color-bg, #fff);
    color: inherit;
    box-shadow: 0 16px 48px rgba(0, 0, 0, 0.22);
  }
  .comments-body {
    display: grid;
    gap: 14px;
    padding: 16px;
  }
  .comment-draft {
    display: grid;
    gap: 8px;
  }
  .comment-draft textarea {
    box-sizing: border-box;
    width: 100%;
    padding: 8px 10px;
    border: 1px solid var(--docen-color-divider, #d1d1d1);
    border-radius: 4px;
    background: transparent;
    color: inherit;
    resize: vertical;
  }
  .comment-draft button,
  .comment footer button {
    justify-self: start;
    padding: 5px 10px;
    border: 1px solid var(--docen-color-divider, #d1d1d1);
    border-radius: 4px;
    background: transparent;
    color: inherit;
    cursor: pointer;
  }
  .comment-list {
    display: grid;
    gap: 10px;
    max-height: min(44vh, 360px);
    overflow: auto;
  }
  .comment-empty {
    margin: 0;
    color: var(--docen-color-fg-muted, #616161);
  }
  .comment {
    padding: 10px 12px;
    border: 1px solid var(--docen-color-divider, #e1e1e1);
    border-radius: 6px;
  }
  .comment header {
    display: flex;
    justify-content: space-between;
    gap: 8px;
    margin-bottom: 5px;
  }
  .comment p {
    margin: 0 0 8px;
    white-space: pre-wrap;
    overflow-wrap: anywhere;
  }
  .comment footer {
    display: flex;
    gap: 6px;
  }
`;

/** The element surface the template binds to — the ref targets only. The
 *  element class structurally matches it (the observables carry the nodes). */
interface PresentationTemplateRefs extends HTMLElement {
  thumbStrip?: HTMLElement;
  thumbSelection?: HTMLElement;
  gridlines?: HTMLElement;
  notesPane?: HTMLElement;
  notesEditor?: HTMLTextAreaElement;
  selectList?: HTMLElement;
}

export const presentationTemplate = html<PresentationTemplateRefs>`
  <docen-workspace>
    <docen-title-bar slot="header" part="header"></docen-title-bar>
    <docen-ribbon slot="ribbon" part="ribbon"></docen-ribbon>
    <div class="slides-panel" slot="task-pane-start" part="slides-panel" hidden>
      <div class="thumb-strip" ${ref("thumbStrip")}>
        <div class="thumb-stage"></div>
        <div class="thumb-selection" ${ref("thumbSelection")}></div>
      </div>
    </div>
    <aside class="select-pane" slot="task-pane-end" part="select-pane" hidden>
      <div class="select-head"></div>
      <div class="select-list" ${ref("selectList")}></div>
    </aside>
    <docen-document-area>
      <div class="docen-canvas" part="page">
        <div class="stage"></div>
        <div class="gridlines" ${ref("gridlines")} hidden></div>
      </div>
      <div class="notes-pane" ${ref("notesPane")} hidden>
        <textarea ${ref("notesEditor")} rows="4" spellcheck="false" aria-label="notes"></textarea>
      </div>
    </docen-document-area>
    <docen-status-bar slot="status" part="status"></docen-status-bar>
  </docen-workspace>
  <input type="file" id="file-input" accept=".pptx" hidden />
  <input type="file" id="picture-input" accept="image/png,image/jpeg,image/gif,image/bmp" hidden />
  <input type="file" id="media-input" accept=".mp4,.mov,.wmv,.avi,.mp3,.wav,.wma,.aac" hidden />
  <input type="file" id="object-input" hidden />
  <docen-find-replace-dialog></docen-find-replace-dialog>
  <docen-link-dialog></docen-link-dialog>
  <docen-chart-data-dialog></docen-chart-data-dialog>
`;
