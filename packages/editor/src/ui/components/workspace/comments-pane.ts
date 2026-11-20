import {
  FASTElement,
  attr,
  css,
  customElement,
  html,
  observable,
  ref,
} from "@microsoft/fast-element";

import { observeLang, t } from "../../i18n/localize";

/** One comment card's data — the host flattens documentExtras.comments into
 *  this shape (children runs joined to a single text) and nests replies under
 *  their thread root through the commentsExtended paraIdParent chain. */
export interface CommentCard {
  id: number;
  author: string;
  initials: string;
  date: string;
  text: string;
  /** The thread's resolved state (w15:done on the commentsExtended entry). */
  resolved?: boolean;
  /** Replies to this comment (top-level cards have none themselves). */
  replies?: CommentCard[];
}

const styles = css`
  :host {
    display: flex;
    flex-direction: column;
    flex: 1;
    min-height: 0;
    box-sizing: border-box;
    font-size: 12px;
  }
  /* Card list — Word's comments pane: one card per comment, a rounded avatar
     with the author's initials, name + timestamp on one row, body under. */
  .list {
    flex: 1;
    min-height: 0;
    overflow: auto;
    padding: 6px;
    display: flex;
    flex-direction: column;
    gap: 6px;
  }
  .empty {
    color: var(--docen-color-text-2, #616161);
    padding: 14px 8px;
    text-align: center;
  }
  .compose {
    flex: 0 0 auto;
    padding: 6px;
    border-bottom: 1px solid var(--docen-color-divider, #e2e2e2);
  }
  .compose > fluent-button {
    width: 100%;
  }
  .card {
    display: grid;
    grid-template-columns: 28px 1fr auto;
    grid-template-rows: auto auto;
    column-gap: 8px;
    padding: 8px;
    border-radius: 4px;
    cursor: pointer;
  }
  .card:hover {
    background: var(--docen-color-subtle-background-hover, #f5f5f5);
  }
  /* The card whose anchored range the caret sits in — Word highlights it
     while the selection is inside the comment's text. */
  .card.active {
    background: var(--docen-color-subtle-selected, #e8f0fb);
  }
  .avatar {
    grid-row: 1 / 3;
    width: 28px;
    height: 28px;
    border-radius: 50%;
    background: var(--docen-color-accent, #0f6cbd);
    color: #fff;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 11px;
    font-weight: 600;
  }
  .meta {
    display: flex;
    align-items: baseline;
    gap: 6px;
    min-width: 0;
  }
  .author {
    font-weight: 600;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  .when {
    color: var(--docen-color-text-2, #616161);
    white-space: nowrap;
    font-size: 11px;
  }
  .actions {
    display: none;
    gap: 2px;
    grid-row: 1;
  }
  .card:hover .actions {
    display: inline-flex;
  }
  .act {
    font-size: 11px;
    color: var(--docen-color-text-1, #242424);
  }
  .body {
    grid-column: 2 / 4;
    margin-top: 2px;
    white-space: pre-wrap;
    overflow-wrap: anywhere;
  }
  /* Inline edit state — the card's body becomes a text area with
     Save / Cancel (Word edits in place, not through a dialog). */
  .edit {
    grid-column: 2 / 4;
    display: flex;
    flex-direction: column;
    gap: 6px;
    margin-top: 2px;
  }
  .edit fluent-textarea {
    width: 100%;
    box-sizing: border-box;
  }
  .edit .row {
    display: flex;
    gap: 6px;
    justify-content: flex-end;
  }
  /* Reply thread — replies indent under the root's text column and share the
     card layout; a resolved thread dims (Word grays resolved conversations). */
  .thread {
    display: flex;
    flex-direction: column;
    gap: 6px;
  }
  .card.reply {
    margin-left: 36px;
  }
  .card.resolved {
    opacity: 0.55;
  }
  .resolved-badge {
    font-size: 10px;
    line-height: 16px;
    color: var(--docen-color-accent, #0f6cbd);
    border: 1px solid currentColor;
    border-radius: 3px;
    padding: 0 4px;
    white-space: nowrap;
  }
  .replybox {
    grid-column: 2 / 4;
    display: flex;
    flex-direction: column;
    gap: 6px;
    margin-top: 2px;
  }
  .replybox fluent-textarea {
    width: 100%;
    box-sizing: border-box;
  }
  .replybox .row {
    display: flex;
    gap: 6px;
    justify-content: flex-end;
  }
`;

const template = html<DocenCommentsPane>`
  <div class="compose" ${ref("composeEl")}></div>
  <div class="list" ${ref("listEl")}></div>
`;

/** `<docen-comments-pane comments active-id>` — Word's comments sidebar: one
 *  card per comment (initials avatar, author, timestamp, body) and an inline
 *  edit state per card. `comments` is JSON `CommentCard[]` in the order the
 *  host computed (document order); `active-id` highlights the card whose
 *  anchored range the selection sits in. Interactions emit `comment:select
 *  {id}` (card click — the host scrolls to the range), `comment:update
 *  {id,text}` and `comment:delete {id}`. Hosts that set `compose-label` also
 *  get an inline composer that emits `comment:create {text}`. */
@customElement({ name: "docen-comments-pane", template, styles })
class DocenCommentsPane extends FASTElement {
  /** JSON CommentCard[] — the document's comments, ordered by the host. */
  @attr comments?: string;
  /** The comment id whose range covers the selection ("" = none). */
  @attr({ attribute: "active-id" }) activeId?: string;
  /** Hide thread-only actions when the host exposes single-cell notes. */
  @attr({ mode: "boolean" }) simple?: boolean;
  /** Adds a host-owned single comment composer when set. */
  @attr({ attribute: "compose-label" }) composeLabel?: string;

  @observable listEl?: HTMLElement;
  @observable composeEl?: HTMLElement;
  #unsubscribe?: () => void;

  commentsChanged(): void {
    this.#renderList();
  }

  activeIdChanged(): void {
    this.#highlightActive();
  }

  composeLabelChanged(): void {
    this.#renderComposer();
  }

  showComposer(): void {
    if (this.composeEl) this.#beginCompose(this.composeEl);
  }

  connectedCallback(): void {
    super.connectedCallback();
    this.#renderList();
    this.#applyI18n();
    this.#unsubscribe = observeLang(() => this.#applyI18n());
  }

  disconnectedCallback(): void {
    this.#unsubscribe?.();
    super.disconnectedCallback();
  }

  /** One card (root or reply). The edit state swaps the body for a text area
   *  + Save/Cancel; roots grow a Reply action and carry their replies below. */
  #renderCard(comment: CommentCard, frag: HTMLElement, isReply = false): void {
    const card = document.createElement("div");
    card.className = isReply ? "card reply" : "card";
    if (comment.resolved) card.classList.add("resolved");
    card.dataset.id = String(comment.id);
    card.addEventListener("click", (e) => {
      if ((e.target as HTMLElement).closest(".actions, .edit, .replybox")) return;
      this.dispatchEvent(
        new CustomEvent("comment:select", {
          bubbles: true,
          composed: true,
          detail: { id: comment.id },
        }),
      );
    });

    const avatar = document.createElement("div");
    avatar.className = "avatar";
    avatar.textContent = comment.initials || comment.author.slice(0, 2).toUpperCase();
    card.append(avatar);

    const meta = document.createElement("div");
    meta.className = "meta";
    const author = document.createElement("span");
    author.className = "author";
    author.textContent = comment.author;
    const when = document.createElement("span");
    when.className = "when";
    if (comment.date) {
      try {
        when.textContent = new Date(comment.date).toLocaleString();
      } catch {
        when.textContent = comment.date;
      }
    }
    meta.append(author, when);
    if (comment.resolved) {
      const badge = document.createElement("span");
      badge.className = "resolved-badge";
      badge.textContent = t("comments.resolved", this);
      meta.append(badge);
    }
    card.append(meta);

    const actions = document.createElement("div");
    actions.className = "actions";
    if (!isReply && !this.simple) {
      const reply = document.createElement("fluent-button");
      reply.setAttribute("appearance", "subtle");
      reply.setAttribute("size", "small");
      reply.className = "act";
      reply.textContent = t("comments.reply", this);
      reply.addEventListener("click", () => this.#beginReply(comment, card));
      const resolve = document.createElement("fluent-button");
      resolve.setAttribute("appearance", "subtle");
      resolve.setAttribute("size", "small");
      resolve.className = "act";
      // Resolving is a thread operation (Word resolves the conversation).
      resolve.textContent = t(comment.resolved ? "comments.reopen" : "comments.resolve", this);
      resolve.addEventListener("click", () => {
        this.dispatchEvent(
          new CustomEvent("comment:resolve", {
            bubbles: true,
            composed: true,
            detail: { id: comment.id, done: !comment.resolved },
          }),
        );
      });
      actions.append(reply, resolve);
    }
    const edit = document.createElement("fluent-button");
    edit.setAttribute("appearance", "subtle");
    edit.setAttribute("size", "small");
    edit.className = "act";
    edit.textContent = t("comments.edit", this);
    edit.addEventListener("click", () => this.#beginEdit(comment, card));
    const del = document.createElement("fluent-button");
    del.setAttribute("appearance", "subtle");
    del.setAttribute("size", "small");
    del.className = "act";
    del.textContent = t("comments.delete", this);
    del.addEventListener("click", () => {
      this.dispatchEvent(
        new CustomEvent("comment:delete", {
          bubbles: true,
          composed: true,
          detail: { id: comment.id },
        }),
      );
    });
    actions.append(edit, del);
    card.append(actions);

    const body = document.createElement("div");
    body.className = "body";
    body.textContent = comment.text;
    card.append(body);

    frag.append(card);
  }

  /** The inline reply box under a thread root (Word's reply entry lives on
   *  the card, not a separate dialog). Posts `comment:reply {parentId,text}`. */
  #beginReply(comment: CommentCard, card: HTMLElement): void {
    if (card.querySelector(".replybox")) return;
    const wrap = document.createElement("div");
    wrap.className = "replybox";
    const area = document.createElement("fluent-textarea") as HTMLTextAreaElement & HTMLElement;
    // `block` drops Fluent's fixed 18rem inline-size (see #beginEdit).
    area.setAttribute("block", "");
    area.setAttribute("rows", "2");
    area.setAttribute("placeholder", t("comments.placeholder", this));
    const row = document.createElement("div");
    row.className = "row";
    const cancel = document.createElement("fluent-button");
    cancel.setAttribute("appearance", "neutral");
    cancel.textContent = t("comments.cancel", this);
    cancel.addEventListener("click", () => wrap.remove());
    const post = document.createElement("fluent-button");
    post.setAttribute("appearance", "accent");
    post.textContent = t("comments.post", this);
    post.addEventListener("click", () => {
      const text = (area.value ?? "").trim();
      if (text)
        this.dispatchEvent(
          new CustomEvent("comment:reply", {
            bubbles: true,
            composed: true,
            detail: { parentId: comment.id, text },
          }),
        );
      wrap.remove();
    });
    area.addEventListener("keydown", (event: KeyboardEvent) => {
      if (event.key === "Enter" && (event.ctrlKey || event.metaKey)) {
        event.preventDefault();
        post.click();
      }
      if (event.key === "Escape") {
        event.preventDefault();
        wrap.remove();
      }
    });
    row.append(cancel, post);
    wrap.append(area, row);
    card.append(wrap);
    requestAnimationFrame(() => {
      const input = (area.shadowRoot?.querySelector("textarea") ?? area) as HTMLElement | null;
      input?.focus();
    });
  }

  #beginEdit(comment: CommentCard, card: HTMLElement): void {
    if (card.querySelector(".edit")) return;
    card.querySelector(".body")?.remove();
    const wrap = document.createElement("div");
    wrap.className = "edit";
    const area = document.createElement("fluent-textarea") as HTMLTextAreaElement & HTMLElement;
    // `block` drops Fluent's fixed 18rem inline-size — without it the inner
    // root box overflows the card (see the floating compose box).
    area.setAttribute("block", "");
    area.setAttribute("rows", "3");
    area.value = comment.text;
    const row = document.createElement("div");
    row.className = "row";
    const cancel = document.createElement("fluent-button");
    cancel.setAttribute("appearance", "neutral");
    cancel.textContent = t("comments.cancel", this);
    cancel.addEventListener("click", () => {
      this.#renderList();
    });
    const save = document.createElement("fluent-button");
    save.setAttribute("appearance", "accent");
    save.textContent = t("comments.save", this);
    save.addEventListener("click", () => {
      const text = (area.value ?? "").trim();
      if (text)
        this.dispatchEvent(
          new CustomEvent("comment:update", {
            bubbles: true,
            composed: true,
            detail: { id: comment.id, text },
          }),
        );
      this.#renderList();
    });
    area.addEventListener("keydown", (event: KeyboardEvent) => {
      if (event.key === "Enter" && (event.ctrlKey || event.metaKey)) {
        event.preventDefault();
        save.click();
      }
      if (event.key === "Escape") {
        event.preventDefault();
        this.#renderList();
      }
    });
    row.append(cancel, save);
    wrap.append(area, row);
    card.append(wrap);
    // Focus the shadow <textarea> — the host itself is not focusable.
    requestAnimationFrame(() => {
      const input = (area.shadowRoot?.querySelector("textarea") ?? area) as HTMLElement | null;
      input?.focus();
    });
  }

  #renderList(): void {
    const list = this.listEl;
    if (!list) return;
    this.#renderComposer();
    list.replaceChildren();
    let cards: CommentCard[] = [];
    try {
      cards = this.comments ? (JSON.parse(this.comments) as CommentCard[]) : [];
    } catch {
      cards = [];
    }
    if (cards.length === 0) {
      const empty = document.createElement("div");
      empty.className = "empty";
      empty.textContent = t("comments.empty", this);
      list.append(empty);
      return;
    }
    const frag = document.createDocumentFragment();
    for (const card of cards) {
      // A thread = the root card plus its replies in one visual group.
      const thread = document.createElement("div");
      thread.className = "thread";
      this.#renderCard(card, thread);
      for (const reply of card.replies ?? []) this.#renderCard(reply, thread, true);
      frag.append(thread);
    }
    list.append(frag);
    this.#highlightActive();
  }

  #renderComposer(): void {
    const host = this.composeEl;
    if (!host) return;
    host.replaceChildren();
    if (!this.composeLabel) return;
    const button = document.createElement("fluent-button");
    button.setAttribute("appearance", "accent");
    button.textContent = this.composeLabel;
    button.addEventListener("click", () => this.#beginCompose(host));
    host.append(button);
  }

  #beginCompose(host: HTMLElement): void {
    if (host.querySelector(".replybox")) return;
    const wrap = document.createElement("div");
    wrap.className = "replybox";
    const area = document.createElement("fluent-textarea") as HTMLTextAreaElement & HTMLElement;
    area.setAttribute("block", "");
    area.setAttribute("rows", "3");
    area.setAttribute("placeholder", t("comments.placeholder", this));
    const row = document.createElement("div");
    row.className = "row";
    const cancel = document.createElement("fluent-button");
    cancel.setAttribute("appearance", "neutral");
    cancel.textContent = t("comments.cancel", this);
    cancel.addEventListener("click", () => this.#renderComposer());
    const post = document.createElement("fluent-button");
    post.setAttribute("appearance", "accent");
    post.textContent = t("comments.post", this);
    post.addEventListener("click", () => {
      const text = (area.value ?? "").trim();
      if (text)
        this.dispatchEvent(
          new CustomEvent("comment:create", {
            bubbles: true,
            composed: true,
            detail: { text },
          }),
        );
      this.#renderComposer();
    });
    area.addEventListener("keydown", (event: KeyboardEvent) => {
      if (event.key === "Enter" && (event.ctrlKey || event.metaKey)) {
        event.preventDefault();
        post.click();
      }
      if (event.key === "Escape") {
        event.preventDefault();
        this.#renderComposer();
      }
    });
    row.append(cancel, post);
    wrap.append(area, row);
    host.replaceChildren(wrap);
    requestAnimationFrame(() => {
      const input = (area.shadowRoot?.querySelector("textarea") ?? area) as HTMLElement | null;
      input?.focus();
    });
  }

  /** Paint the active card and bring it into the pane's viewport — the scroll
   *  stays inside .list (manual scrollTop), never the page behind the pane. */
  #highlightActive(): void {
    const list = this.listEl;
    if (!list) return;
    const id = this.activeId;
    for (const el of list.querySelectorAll<HTMLElement>(".card")) {
      const on = id != null && id !== "" && el.dataset.id === id;
      el.classList.toggle("active", on);
      if (on) list.scrollTop = el.offsetTop - list.clientHeight / 2 + el.clientHeight / 2;
    }
  }

  #applyI18n(): void {
    this.#renderList();
  }
}

export default DocenCommentsPane;
