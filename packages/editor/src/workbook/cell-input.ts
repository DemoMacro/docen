import type { RichTextRunOptions } from "@office-open/xlsx";

import { richTextLinesOf, type RichTextStyle } from "./rich-text";

export type CellField = HTMLInputElement | HTMLTextAreaElement;

interface CellInputOptions {
  readonly reference: string;
  readonly value: string;
  readonly wrap: boolean;
  readonly alignment: string;
  readonly font: RichTextStyle;
}

export class CellInput {
  #field: CellField;

  get field(): CellField {
    return this.#field;
  }

  constructor(
    host: HTMLElement,
    private readonly options: CellInputOptions,
    private readonly onInput: (value: string) => void,
  ) {
    const { value, wrap, font, alignment, reference } = options;
    const field = host.ownerDocument.createElement(
      wrap || value.includes("\n") ? "textarea" : "input",
    );
    field.className = "editor";
    field.dataset.reference = reference;
    field.style.textAlign = alignment;
    field.style.fontFamily = font.fontFamily ?? "Arial";
    field.style.fontSize = `${font.fontSize}px`;
    field.style.fontWeight = font.fontWeight;
    field.style.fontStyle = font.fontStyle;
    field.style.color = font.fill;
    field.value = value;
    this.#field = field;
    field.addEventListener("input", this.#notify);
    host.append(field);
  }

  focus(): void {
    this.field.focus();
    const end = this.field.value.length;
    this.field.setSelectionRange(end, end);
  }

  insertLineBreak(): void {
    const field = this.field;
    const start = field.selectionStart ?? field.value.length;
    const end = field.selectionEnd ?? start;
    if (field.localName === "input") {
      const textarea = field.ownerDocument.createElement("textarea");
      textarea.className = field.className;
      textarea.style.cssText = field.style.cssText;
      textarea.value = field.value;
      textarea.dataset.reference = this.options.reference;
      field.removeEventListener("input", this.#notify);
      textarea.addEventListener("input", this.#notify);
      field.replaceWith(textarea);
      this.#field = textarea;
      textarea.focus();
    }
    this.field.setRangeText("\n", start, end, "end");
    this.#notify();
  }

  caretAtPoint(
    clientX: number,
    clientY: number,
    scale: number,
    vertical: string | undefined,
    runs: RichTextRunOptions[],
  ): void {
    const { field } = this;
    const rect = field.getBoundingClientRect();
    if (rect.width <= 0 || field.value.length === 0) return;
    const context = field.ownerDocument.createElement("canvas").getContext("2d");
    const wrapWidth = Math.max(1, rect.width / scale - 14);
    const lines = richTextLinesOf(
      runs,
      this.options.font,
      wrapWidth,
      field.localName === "textarea",
      (_color, fallback) => fallback,
      (text, font) => {
        if (!context) return text.length * font.fontSize * 0.55;
        context.font = `${font.fontStyle} ${font.fontWeight} ${font.fontSize}px ${font.fontFamily ?? "Arial"}`;
        return context.measureText(text).width;
      },
    );
    const totalHeight = lines.reduce((height, line) => height + line.height, 0);
    const cellHeight = rect.height / scale;
    let textTop = 5;
    if (vertical === "center") textTop = Math.max(2, (cellHeight - totalHeight) / 2);
    if (vertical === "bottom") textTop = Math.max(2, cellHeight - totalHeight - 3);
    const targetY = (clientY - rect.top + field.scrollTop) / scale - textTop;
    let lineIndex = 0;
    let lineTop = 0;
    while (lineIndex < lines.length - 1 && targetY >= lineTop + lines[lineIndex]!.height) {
      lineTop += lines[lineIndex]!.height;
      lineIndex += 1;
    }
    const line = lines[lineIndex]!;
    const remaining = Math.max(0, wrapWidth - line.width);
    let alignOffset = 0;
    if (this.options.alignment === "right") alignOffset = remaining;
    if (this.options.alignment === "center") alignOffset = remaining / 2;
    let targetX = Math.max(0, (clientX - rect.left) / scale - 7 - alignOffset);
    let position = line.start;
    let characterIndex = 0;
    for (const character of field.value.slice(line.start, line.end)) {
      const width = line.advances[characterIndex++] ?? 0;
      if (targetX < width / 2) break;
      position += character.length;
      if (targetX < width) break;
      targetX -= width;
    }
    field.setSelectionRange(position, position);
  }

  destroy(): void {
    this.field.removeEventListener("input", this.#notify);
    this.field.remove();
  }

  #notify = (): void => this.onInput(this.field.value);
}
