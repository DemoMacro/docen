// Inline run projection: text runs (rPr resolved over the paragraph
// default), hard breaks, tabs, pictures, footnote/endnote references, fields
// (PAGE/NUMPAGES dynamic, complex-field results re-hydrated), and the
// container children (hyperlink / tracked insertion / deletion).

import { resolveChartColors } from "@docen/core/paint";
import {
  emuToPx,
  ptToPx,
  twipToPx,
  type LayoutCombine,
  type LayoutInline,
  type LayoutTextStyle,
} from "@docen/layout";

import { mergeStyleChain } from "../style-cascade";
import type { MarkupDisplay, ProjectContext } from "./context";
import {
  cropOf,
  outlineOf,
  pictureAdjustOf,
  projectDrawing,
  projectVmlInline,
  smartArtMemberOf,
} from "./drawing";
import { isRecord, measureEmu, num, str, unescapeXml, type Rec } from "./guards";
import { projectMath } from "./math";
import { metafileMembers, pictureSrc } from "./media";
import { romanNumeral } from "./numbering";
import { fontAttr, kerningEnabled, toFamily, runStyleOf } from "./styles";
import { vmlHorizontalRule, vmlTextBlocks } from "./vml";

/** Word display presets merged UNDER a container's runs (explicit run props
 *  win per field): tracked insertions underline and tracked deletions strike
 *  in the first author's revision red — Word's "By author" palette starts at
 *  red, and a single default author sees red for every revision. Hyperlinks
 *  carry no preset: Word styles them only via the run's "Hyperlink" character
 *  style (w:rStyle), which the cascade resolves per run. */
const INSERTION_DISPLAY = { underline: { type: "single" }, color: "FF0000" } as const;
const DELETION_DISPLAY = { strike: true, color: "FF0000" } as const;

/** The optional note metadata carried by a projected text atom. */
type NoteRefMetadata = Extract<LayoutInline, { kind: "text" }>["noteRef"];

/** One revision mark's effective view under the display state: a mark whose
 *  author sits outside the filter renders as accepted ("none") no matter the
 *  view; simple/no-markup share the accepted rendering. */
function effectiveView(markup: MarkupDisplay | undefined, mark: Rec): "all" | "none" | "original" {
  const view = markup?.view ?? "all";
  const authors = markup?.authors;
  if (view === "simple" || view === "none") return "none";
  if (!authors || authors.length === 0) return view;
  const author = str(mark.author) ?? "";
  return author !== "" && authors.includes(author) ? view : "none";
}

/** Memo for complex-field result XML tokenization, keyed by the verbatim
 *  string. The projection re-runs per transaction and a TOC-dense document
 *  re-tokenizes the same cached results every keystroke; the XML only changes
 *  when the field updates. Cleared wholesale at the cap — distinct result
 *  strings per document are few. */
const FIELD_TOKEN_CACHE_CAP = 64;
const fieldTokenCache = new Map<string, string[]>();

function fieldResultTokens(xml: string): string[] {
  const cached = fieldTokenCache.get(xml);
  if (cached) return cached;
  if (fieldTokenCache.size >= FIELD_TOKEN_CACHE_CAP) fieldTokenCache.clear();
  const tokens = xml.match(/<w:(fldChar|instrText|tab|t)\b[^>]*(?:\/>|>([\s\S]*?)<\/w:\1>)/g) ?? [];
  fieldTokenCache.set(xml, tokens);
  return tokens;
}

/** A footnote/endnote reference's note id — the bare number form (`{
 *  footnoteReference: 1 }` / `{ endnoteReference: 1 }`) or the option object
 *  form (`{ id }`); anything else is not one. */
function noteRefId(child: Rec, key: "footnoteReference" | "endnoteReference"): number | undefined {
  const ref = child[key];
  if (typeof ref === "number") return ref;
  if (isRecord(ref)) return num(ref.id);
  return undefined;
}

function customMarkFollows(child: Rec, key: "footnoteReference" | "endnoteReference"): boolean {
  const ref = child[key];
  return isRecord(ref) && ref.customMarkFollows === true;
}

/** The displayed ordinal for a note id — assign the next number on first
 *  reference, reuse it afterward (the Nth distinct note referenced shows N). */
function noteOrdinal(ordinals: Map<number, number>, id: number): number {
  let ordinal = ordinals.get(id);
  if (ordinal == null) {
    ordinal = ordinals.size + 1;
    ordinals.set(id, ordinal);
  }
  return ordinal;
}

/** `w:sym/@w:char` is a hex code point; Word paints it in the symbol font's
 *  own encoding (Symbol F0A7 is the private-use glyph, not ASCII conversion). */
function symbolCodePoint(symbol: Rec): number | undefined {
  const raw = str(symbol.char);
  if (!raw || !/^[0-9a-f]+$/i.test(raw)) return undefined;
  const codePoint = Number.parseInt(raw, 16);
  return Number.isSafeInteger(codePoint) && codePoint > 0 ? codePoint : undefined;
}

/** A short structural label for a formula placeholder box — the outermost
 *  structure's glyph approximation (√□, □/□, ∑□), not a rendering of it. */
const COMBINE_BRACKETS: Record<string, "round" | "square" | "angle" | "curly"> = {
  round: "round",
  square: "square",
  angle: "angle",
  curly: "curly",
};

/** Two-lines-in-one metadata (w:eastAsianLayout @w:combine) for a run's text:
 *  the two lines the run packs into and its optional bracket pair. Word's
 *  dialog lets spaces mark the split — folded away here for an even split of
 *  the remaining characters. */
function combineOf(rPr: Rec, text: string): LayoutCombine | undefined {
  const layout = isRecord(rPr.eastAsianLayout) ? rPr.eastAsianLayout : {};
  const on = layout.combine === true || layout.combine === "1" || layout.combine === 1;
  if (!on) return undefined;
  // Word's dialog marks the split with a space — honor it; an unsplit text
  // folds to an even split of the whitespace-free run.
  const at = text.indexOf(" ");
  const [first, second] =
    at >= 0 ? [text.slice(0, at), text.slice(at + 1)] : evenSplit(text.replace(/\s+/g, ""));
  if (!first && !second) return undefined;
  const bracket = str(layout.combineBrackets);
  return {
    first,
    second,
    ...(bracket && COMBINE_BRACKETS[bracket] ? { bracket: COMBINE_BRACKETS[bracket] } : {}),
  };
}

/** Even two-lines-in-one split — the shorter second line takes the tail. */
function evenSplit(text: string): [string, string] {
  const half = Math.ceil(text.length / 2);
  return [text.slice(0, half), text.slice(half)];
}

/** A legacy OLE preview's CSS point size (`9.75pt`) in px. */
function previewSizePx(value: unknown): number | undefined {
  if (typeof value === "number") return Number.isFinite(value) && value > 0 ? value : undefined;
  if (typeof value !== "string") return undefined;
  const match = /^([\d.]+)(px|pt|pc|pi|in|cm|mm)$/.exec(value);
  if (!match) return undefined;
  const amount = Number(match[1]);
  if (!Number.isFinite(amount) || amount <= 0) return undefined;
  switch (match[2]) {
    case "px":
      return amount;
    case "pt":
      return ptToPx(amount);
    case "pc":
    case "pi":
      return ptToPx(amount * 12);
    case "in":
      return amount * 96;
    case "cm":
      return (amount * 96) / 2.54;
    case "mm":
      return (amount * 96) / 25.4;
  }
}

function previewTypeOf(type: unknown, data: unknown): string {
  const explicit = str(type)?.toLowerCase();
  if (explicit) return explicit;
  if (typeof data === "string" && data.startsWith("data:")) {
    const comma = data.indexOf(",");
    const mime = data
      .slice(5, comma < 0 ? undefined : comma)
      .split(";")[0]
      ?.toLowerCase();
    switch (mime) {
      case "image/jpeg":
        return "jpg";
      case "image/png":
        return "png";
      case "image/gif":
        return "gif";
      case "image/bmp":
        return "bmp";
      case "image/tiff":
        return "tif";
      case "image/svg+xml":
        return "svg";
    }
  }
  return "wmf";
}

/** Inline content: text runs (rPr resolved over the paragraph default), hard
 *  breaks, pictures (paragraph-child or run-child slot), and the container
 *  children (hyperlink / insertion / deletion — their runs project with the
 *  Word display preset above) as atoms. The members arrive as unknown — the
 *  ParagraphChild union is wide and its runtime shapes are looser still
 *  (compile pushes `{text, …rPr}` run forms), so each leg is validated rather
 *  than trusted.
 *  The remaining inline atoms project as their own kinds: tab/break as zero
 *  width, charts through the picture member-replay channel, fields dynamic
 *  or re-hydrated from cached results, math as a structured OMML layout atom. */
export function projectRuns(
  runs: readonly unknown[],
  chainRPr: Rec,
  docRPr: Rec,
  defRun: LayoutTextStyle,
  ctx: ProjectContext,
): LayoutInline[] {
  const { openComments } = ctx;
  const out: LayoutInline[] = [];
  const textStyleOf = (rPr: Rec): LayoutTextStyle => {
    // A run's character style (w:rStyle, e.g. a body link's "Hyperlink") slots
    // between the paragraph-style chain and direct formatting: its props beat
    // chainRPr/docRPr (they land in `own`), and an explicit rPr field beats it
    // (the spread keeps rPr's keys on top). Word paints w:hyperlink content
    // solely through this style — the container itself carries no look.
    const styleId = str(rPr.style);
    const charRun = styleId ? mergeStyleChain(ctx.characterStyles, styleId).run : undefined;
    const own = runStyleOf(charRun ? { ...charRun, ...rPr } : rPr, ctx.themeColors);
    const isNoteRun = ctx.currentNoteOrdinal != null;
    const chainSizeRaw = num(chainRPr.size);
    const chainSize = isNoteRun && chainSizeRaw === 20 ? 10 : chainSizeRaw;
    const effectiveSizePt = own.sizePt ?? chainSize ?? num(docRPr.size) ?? (isNoteRun ? 10 : 12);
    const kerningThresholdPt = own.kerningThresholdPt ?? num(chainRPr.kern) ?? num(docRPr.kern);
    return {
      family:
        toFamily(own.font, fontAttr(chainRPr.font) ?? fontAttr(docRPr.font), ctx.themeFonts) ??
        defRun.family,
      sizePx: ptToPx(effectiveSizePt),
      ...(styleId ? { styleId } : {}),
      kerning: kerningEnabled(kerningThresholdPt, effectiveSizePt) ?? defRun.kerning,
      hidden: own.hidden ?? defRun.hidden,
      bold: own.bold ?? defRun.bold,
      italic: own.italic ?? defRun.italic,
      color: own.color ?? defRun.color,
      highlight: own.highlight ?? str(chainRPr.highlight) ?? str(docRPr.highlight),
      shadingFill:
        own.shadingFill ??
        str((isRecord(chainRPr.shading) ? chainRPr.shading : undefined)?.fill) ??
        str((isRecord(docRPr.shading) ? docRPr.shading : undefined)?.fill) ??
        defRun.shadingFill,
      underline: own.underline ?? defRun.underline,
      underlineStyle: own.underlineStyle ?? defRun.underlineStyle,
      underlineColor: own.underlineColor ?? defRun.underlineColor,
      strikethrough: own.strikethrough ?? defRun.strikethrough,
      letterSpacingPx:
        own.characterSpacingTw != null ? twipToPx(own.characterSpacingTw) : defRun.letterSpacingPx,
      verticalAlign: own.verticalAlign ?? defRun.verticalAlign,
      allCaps: own.allCaps ?? defRun.allCaps,
      smallCaps: own.smallCaps ?? defRun.smallCaps,
    };
  };
  const displayedText = (style: LayoutTextStyle, text: string): string => {
    // Word transforms the displayed glyphs, not the stored text. Transform
    // here so wrapping, the PDF projection and paint all measure the display
    // string without a painter-side transform.
    if (style.allCaps) return text.toUpperCase();
    if (style.smallCaps) return text.replace(/\p{Ll}/gu, (letter) => letter.toUpperCase());
    return text;
  };
  const pushText = (text: string, rPr: Rec): void => {
    if (!text) return;
    const style = textStyleOf(rPr);
    if (style.hidden) return;
    const displayed = displayedText(style, text);
    // Read per atom — openComments mutates as the walk opens/closes ranges.
    const commentIds =
      openComments && openComments.size > 0 ? [...openComments].sort((a, b) => a - b) : undefined;
    // Two-lines-in-one (双行合一 / 合并字符): the run packs into two
    // half-size lines; the dialog's spaces mark the split in Word, here
    // folded away for an even split.
    const combine = combineOf(rPr, text);
    out.push({
      kind: "text",
      text: displayed,
      style,
      commentIds,
      ...(combine ? { combine } : {}),
    });
  };
  /** A field (w:fldSimple / complexField): PAGE/NUMPAGES become dynamic atoms
   *  (the painter resolves the number per page — `text` is a measuring
   *  placeholder); anything else renders its cached result. Every field atom
   *  carries its descriptor (instruction verbatim + cached result) so the
   *  render pass can re-resolve it and Alt+F9 can show the code. A structured
   *  result (resultRunsXml — present when the result runs hold anything but
   *  plain text, e.g. a TOC hyperlink's tab + nested PAGEREF) is re-hydrated
   *  item by item; only then does the flat `result` string stand in. */
  const pushField = (field: Rec, rPr: Rec): void => {
    const raw = typeof field.instruction === "string" ? field.instruction.trim() : "";
    const instr = raw.toUpperCase();
    const cached =
      typeof field.result === "string" ? field.result : (field.cachedValue as string | undefined);
    const style = textStyleOf(rPr);
    const descriptor = raw
      ? { instruction: raw, ...(typeof cached === "string" ? { result: cached } : {}) }
      : {};
    if (ctx.showFieldCodes && raw) {
      // Alt+F9: the instruction verbatim in place of every result.
      out.push({ kind: "text", text: displayedText(style, raw), style, ...descriptor });
    } else if (
      instr.startsWith("PAGE") &&
      !instr.startsWith("PAGES") &&
      !instr.startsWith("PAGEREF")
    ) {
      out.push({ kind: "text", text: "0", style, field: "page", ...descriptor });
    } else if (instr.startsWith("NUMPAGES")) {
      out.push({ kind: "text", text: "0", style, field: "numPages", ...descriptor });
    } else if (typeof field.resultRunsXml === "string") {
      // A structured result (TOC entry, nested field) re-hydrates item by
      // item and outranks the flat-result placeholder branches.
      pushFieldResultRuns(field.resultRunsXml, rPr);
    } else if (/^SECTION(PAGES)?\b/.test(instr)) {
      // The render pass re-resolves the section numbering live; keep a
      // measuring placeholder when the document cached no result so the atom
      // stays on a line the resolve walk visits.
      out.push({ kind: "text", text: cached || "0", style, ...descriptor });
    } else if (raw) {
      // Emit the atom even for an empty cache: the render pass and the update
      // commands resolve the field from its descriptor, and Word keeps the
      // (empty) field mark too.
      out.push({ kind: "text", text: displayedText(style, cached ?? ""), style, ...descriptor });
    } else if (cached) {
      pushText(cached, rPr);
    }
  };
  /** Walk a complex field's verbatim result-run XML: text runs become text,
   *  w:tab atoms become tab jumps, and a nested field (a TOC entry's PAGEREF)
   *  contributes its separated result — instruction runs are skipped. */
  const pushFieldResultRuns = (xml: string, rPr: Rec): void => {
    // Stack of nested fields, each "instr" until its separate, then "result".
    const stack: ("instr" | "result")[] = [];
    const tokens = fieldResultTokens(xml);
    for (const tk of tokens) {
      if (tk.startsWith("<w:fldChar")) {
        const type = /w:fldCharType="(\w+)"/.exec(tk)?.[1];
        if (type === "begin") stack.push("instr");
        else if (type === "separate" && stack.length > 0) stack[stack.length - 1] = "result";
        else if (type === "end") stack.pop();
      } else if (tk.startsWith("<w:instrText")) {
        continue;
      } else if (stack[stack.length - 1] === "instr") {
        continue;
      } else if (tk.startsWith("<w:tab")) {
        out.push({ kind: "tab" });
      } else {
        const text = unescapeXml(/>([\s\S]*?)<\/w:t>$/.exec(tk)?.[1] ?? "");
        pushText(text, rPr);
      }
    }
  };
  /** Flatten a w:rt / w:rubyBase content's runs to plain text — the
   *  annotation has no formatting of its own beyond its font size. */
  const rubyContentText = (content: unknown): string => {
    if (!isRecord(content) || !Array.isArray(content.children)) return "";
    let text = "";
    for (const c of content.children) {
      if (typeof c === "string") text += c;
      else if (isRecord(c) && typeof c.text === "string") text += c.text;
    }
    return text;
  };
  const pushRuby = (ruby: Rec, rPr: Rec): void => {
    const baseText = rubyContentText(ruby.base);
    if (!baseText) return;
    const props = isRecord(ruby.properties) ? ruby.properties : {};
    const style = textStyleOf(rPr);
    // Word's default annotation is half the base size (w:hps absent).
    const sizePt = num(props.fontSize);
    out.push({
      kind: "text",
      text: baseText,
      style,
      ruby: {
        text: rubyContentText(ruby.text),
        alignment: str(props.alignment),
        fontSizePx: sizePt != null ? ptToPx(sizePt) : style.sizePx / 2,
      },
    });
  };
  const pushPicture = (pic: Rec): void => {
    // A floating picture is an anchored drawing (projectDrawings), not an
    // inline atom — projecting it here too would double-render it.
    if (isRecord(pic.floating)) return;
    const tr = isRecord(pic.transformation) ? pic.transformation : {};
    const w = measureEmu(tr.width);
    const h = measureEmu(tr.height);
    if (w != null && h != null) {
      const widthPx = emuToPx(w);
      const heightPx = emuToPx(h);
      // The metafile replay (WMF vector layers) is the main battlefield for
      // inline pictures — the flat DIB src only fills in when replay fails.
      // A flat src carries its a:srcRect crop; a replay folds the same crop
      // into its frame mapping — dropping it stretches the WHOLE source into
      // the extent box.
      const members = metafileMembers(pic, widthPx, heightPx, cropOf(pic));
      const adjust = pictureAdjustOf(pic);
      const line = outlineOf(pic.outline);
      out.push({
        kind: "picture",
        widthPx,
        heightPx,
        src: members ? undefined : pictureSrc(pic),
        crop: members ? undefined : cropOf(pic),
        members,
        // a:xfrm @rot (degrees) — Word tilts inline pictures about the
        // extent's center just like floating ones.
        ...(typeof tr.rotation === "number" && tr.rotation !== 0 ? { rotation: tr.rotation } : {}),
        ...(tr.flipHorizontal === true ? { flipH: true } : {}),
        ...(tr.flipVertical === true ? { flipV: true } : {}),
        ...(adjust?.filter ? { filter: adjust.filter } : {}),
        ...(adjust?.opacity != null ? { opacity: adjust.opacity } : {}),
        ...(adjust?.shadow ? { shadow: adjust.shadow } : {}),
        ...(line ? { line } : {}),
      });
    }
  };
  /** One nesting level's walk. `preset` carries the enclosing containers'
   *  display fields (outermost first, an inner leg overrides) merged under
   *  each run's own rPr — explicit run props always win per field. */
  const pushRuns = (items: readonly unknown[], preset: Rec): void => {
    let pendingNoteRef: NoteRefMetadata;
    for (const child of items) {
      if (typeof child === "string") {
        pushText(child, preset);
        continue;
      }
      if (!isRecord(child)) continue;
      // A content control is transparent in the run walk: its children project
      // as plain runs under the same preset (the control's properties are
      // metadata, not run formatting — Word's default view shows the content
      // bare).
      if (isRecord(child.sdt) && Array.isArray(child.sdt.children)) {
        pushRuns(child.sdt.children as readonly unknown[], preset);
        continue;
      }
      if (isRecord(child.smartTag) && Array.isArray(child.smartTag.children)) {
        pushRuns(child.smartTag.children as readonly unknown[], preset);
        continue;
      }
      if (isRecord(child.customXml) && Array.isArray(child.customXml.children)) {
        pushRuns(child.customXml.children as readonly unknown[], preset);
        continue;
      }
      if (isRecord(child.dir) && Array.isArray(child.dir.children)) {
        pushRuns(child.dir.children as readonly unknown[], preset);
        continue;
      }
      if (isRecord(child.bdo) && Array.isArray(child.bdo.children)) {
        pushRuns(child.bdo.children as readonly unknown[], preset);
        continue;
      }
      // Comment range markers are zero-width: a start opens tinting for every
      // text atom after it, an end closes it. The set lives across paragraphs
      // (the caller's walk), matching Word's range semantics.
      if (isRecord(child.commentRangeStart) && num(child.commentRangeStart.id) != null)
        openComments?.add(num(child.commentRangeStart.id)!);
      if (isRecord(child.commentRangeEnd) && num(child.commentRangeEnd.id) != null)
        openComments?.delete(num(child.commentRangeEnd.id)!);
      const rPr: Rec = { ...preset, ...child };
      // A footnote/endnote reference is a superscript ordinal (Word's
      // FootnoteReference/EndnoteReference style look) — numbered by
      // first-reference order, the same id twice showing the same number;
      // endnotes paint lowercase Roman (Word's endnote default numFmt). The
      // reference run's own rPr still applies.
      const fnRefId = noteRefId(child, "footnoteReference");
      if (fnRefId != null) {
        // w:customMarkFollows suppresses Word's automatic number; the custom
        // mark itself follows in the next atom and carries the reference.
        if (customMarkFollows(child, "footnoteReference")) {
          pendingNoteRef = {
            kind: "footnote",
            id: fnRefId,
            ordinal: ctx.footnoteOrdinals.size + 1,
          };
        } else {
          const ordinal = noteOrdinal(ctx.footnoteOrdinals, fnRefId);
          out.push({
            kind: "text",
            text: String(ordinal),
            style: { ...textStyleOf(rPr), verticalAlign: "superscript" },
            noteRef: { kind: "footnote", id: fnRefId, ordinal },
          });
        }
      }
      const enRefId = noteRefId(child, "endnoteReference");
      if (enRefId != null) {
        if (customMarkFollows(child, "endnoteReference")) {
          pendingNoteRef = { kind: "endnote", id: enRefId, ordinal: ctx.endnoteOrdinals.size + 1 };
        } else {
          const ordinal = noteOrdinal(ctx.endnoteOrdinals, enRefId);
          out.push({
            kind: "text",
            text: romanNumeral(ordinal, false),
            style: { ...textStyleOf(rPr), verticalAlign: "superscript" },
            noteRef: { kind: "endnote", id: enRefId, ordinal },
          });
        }
      }
      if (child.footnoteRef === true) {
        out.push({
          kind: "text",
          text: String(ctx.currentNoteOrdinal ?? 1),
          style: { ...textStyleOf(rPr), verticalAlign: "superscript" },
        });
      }
      if (child.endnoteRef === true) {
        out.push({
          kind: "text",
          text: romanNumeral(ctx.currentNoteOrdinal ?? 1, false),
          style: { ...textStyleOf(rPr), verticalAlign: "superscript" },
        });
      }
      if (child.break != null) out.push({ kind: "break" });
      if (typeof child.text === "string") pushText(child.text, rPr);
      const symbol = isRecord(child.symbolRun) ? child.symbolRun : undefined;
      const codePoint = symbol ? symbolCodePoint(symbol) : undefined;
      if (symbol && codePoint != null) {
        // The converter nests a round-tripped symbol's run properties under
        // symbolRun; unwrap them so its character style sizes the glyph.
        const symbolRPr = {
          ...rPr,
          ...(symbol.style == null ? {} : { style: symbol.style }),
          ...(isRecord(symbol.style) ? symbol.style : {}),
          ...(str(symbol.symbolFont) ? { font: symbol.symbolFont } : {}),
        };
        const item: LayoutInline = {
          kind: "text",
          text: String.fromCodePoint(codePoint),
          style: textStyleOf(symbolRPr),
        };
        if (pendingNoteRef) item.noteRef = pendingNoteRef;
        out.push(item);
        pendingNoteRef = undefined;
      }
      // A phonetic guide (w:ruby — Word's 拼音指南): the base text stays the
      // atom's own text (the guide rides as paint metadata); consumed here so
      // the children walk below does not re-emit the base runs verbatim.
      if (isRecord(child.ruby)) pushRuby(child.ruby, rPr);
      if (child.tab != null) out.push({ kind: "tab" });
      if (isRecord(child.math)) {
        const math = projectMath(child.math, textStyleOf(rPr).sizePx);
        out.push({
          kind: "math",
          ...math,
        });
      }
      if (isRecord(child.picture)) pushPicture(child.picture);
      if (isRecord(child.wordprocessingCanvas) && !isRecord(child.wordprocessingCanvas.floating)) {
        const canvas = projectDrawing(child.wordprocessingCanvas, ctx);
        if (canvas) {
          out.push({
            kind: "picture",
            widthPx: canvas.width,
            heightPx: canvas.height,
            members: canvas.members,
            ...(canvas.rotation ? { rotation: canvas.rotation } : {}),
          });
        }
      }
      if (isRecord(child.smartArt) && !isRecord(child.smartArt.floating)) {
        const smartArt = child.smartArt;
        const transformation = isRecord(smartArt.transformation) ? smartArt.transformation : {};
        const width = measureEmu(transformation.width);
        const height = measureEmu(transformation.height);
        if (width != null && height != null && width > 0 && height > 0) {
          const widthPx = emuToPx(width);
          const heightPx = emuToPx(height);
          const member = smartArtMemberOf(smartArt, widthPx, heightPx);
          if (member) {
            out.push({
              kind: "picture",
              widthPx,
              heightPx,
              members: [member],
              ...(typeof transformation.rotation === "number" && transformation.rotation
                ? { rotation: transformation.rotation }
                : {}),
              ...(transformation.flipHorizontal === true ? { flipH: true } : {}),
              ...(transformation.flipVertical === true ? { flipV: true } : {}),
            });
          }
        }
      }
      if (isRecord(child.pict)) {
        const rule = vmlHorizontalRule(child.pict);
        if (rule) {
          out.push({
            kind: "horizontalRule",
            widthPx: rule.widthPx,
            ...(rule.widthPercent == null ? {} : { widthPercent: rule.widthPercent }),
            heightPx: rule.heightPx,
            ...(rule.color ? { color: rule.color } : {}),
          });
        } else if (Array.isArray(child.pict.children)) {
          const vml = projectVmlInline(child.pict);
          if (vml) {
            out.push({ kind: "picture", ...vml });
          } else if (hasNonAbsoluteVmlText(child.pict)) {
            out.push(...vmlTextInline(child.pict, textStyleOf(rPr)));
          }
        } else {
          out.push(...vmlTextInline(child.pict, textStyleOf(rPr)));
        }
      }
      if (isRecord(child.object)) {
        const object = child.object;
        const iconImage = isRecord(object.iconImage) ? object.iconImage : undefined;
        const data = iconImage?.data;
        const type = previewTypeOf(iconImage?.type, data);
        const width = previewSizePx(
          object.width ?? (isRecord(object.style) ? object.style.width : undefined),
        );
        const height = previewSizePx(
          object.height ?? (isRecord(object.style) ? object.style.height : undefined),
        );
        if (
          (data instanceof Uint8Array || typeof data === "string") &&
          width != null &&
          height != null
        )
          pushPicture({
            type,
            data,
            transformation: { width: width * 9525, height: height * 9525 },
          });
      }
      if (isRecord(child.chart)) {
        // An inline chart paints through the picture box's member replay
        // channel (same contract as a metafile replay): the box measures from
        // the transformation, the renderer's chart painter draws the member.
        // A floating chart is an anchored drawing (projectDrawings) — skipped
        // here to avoid double-rendering.
        const chart = resolveChartColors(child.chart, {
          themeColors: ctx.themeColors,
          colorMapping: isRecord(child.chart.colorMappingOverride)
            ? child.chart.colorMappingOverride
            : undefined,
        });
        const tr = isRecord(chart.transformation) ? chart.transformation : {};
        const w = measureEmu(tr.width);
        const h = measureEmu(tr.height);
        if (w != null && h != null && !isRecord(chart.floating)) {
          const widthPx = emuToPx(w);
          const heightPx = emuToPx(h);
          out.push({
            kind: "picture",
            widthPx,
            heightPx,
            members: [{ kind: "chart", x: 0, y: 0, width: widthPx, height: heightPx, chart }],
            ...(typeof tr.rotation === "number" && tr.rotation !== 0
              ? { rotation: tr.rotation }
              : {}),
          });
        }
      }
      if (isRecord(child.chartEx) && !isRecord(child.chartEx.floating)) {
        const chartEx = resolveChartColors(child.chartEx, {
          themeColors: ctx.themeColors,
          colorMapping: isRecord(child.chartEx.colorMappingOverride)
            ? child.chartEx.colorMappingOverride
            : isRecord(child.chartEx.colorMapping)
              ? child.chartEx.colorMapping
              : undefined,
        });
        const transformation = isRecord(chartEx.transformation) ? chartEx.transformation : {};
        const width = measureEmu(transformation.width);
        const height = measureEmu(transformation.height);
        if (width != null && height != null && width > 0 && height > 0) {
          const widthPx = emuToPx(width);
          const heightPx = emuToPx(height);
          out.push({
            kind: "picture",
            widthPx,
            heightPx,
            members: [
              {
                kind: "chartEx",
                x: 0,
                y: 0,
                width: widthPx,
                height: heightPx,
                chartEx,
              },
            ],
            ...(typeof transformation.rotation === "number" && transformation.rotation
              ? { rotation: transformation.rotation }
              : {}),
            ...(transformation.flipHorizontal === true ? { flipH: true } : {}),
            ...(transformation.flipVertical === true ? { flipV: true } : {}),
          });
        }
      }
      if (isRecord(child.complexField)) pushField(child.complexField, rPr);
      if (isRecord(child.simpleField)) pushField(child.simpleField, rPr);
      if (isRecord(child.hyperlink) && Array.isArray(child.hyperlink.children)) {
        pushRuns(child.hyperlink.children, preset);
      }
      if (isRecord(child.insertion) && Array.isArray(child.insertion.children)) {
        // Word's Display for Review: a revision outside the author filter (or
        // in simple/no-markup view) shows as accepted — plain text; the
        // original view drops shown insertions entirely.
        const eff = effectiveView(ctx.markup, child.insertion);
        if (eff !== "original") {
          pushRuns(
            child.insertion.children,
            eff === "all" ? { ...preset, ...INSERTION_DISPLAY } : preset,
          );
        }
      }
      if (isRecord(child.deletion) && Array.isArray(child.deletion.children)) {
        const eff = effectiveView(ctx.markup, child.deletion);
        if (eff === "all") pushRuns(child.deletion.children, { ...preset, ...DELETION_DISPLAY });
        else if (eff === "original") pushRuns(child.deletion.children, preset);
      }
      if (Array.isArray(child.children)) pushRuns(child.children, rPr);
    }
  };
  pushRuns(runs, {});
  return out;
}

function hasNonAbsoluteVmlText(value: unknown): boolean {
  if (!isRecord(value)) return false;
  if (!Array.isArray(value.children)) return false;
  return value.children.some((child) => {
    if (!isRecord(child) || "group" in child) return false;
    return Object.values(child).some((shape) => {
      if (!isRecord(shape) || !isRecord(shape.textbox)) return false;
      const style = isRecord(shape.style) ? shape.style : {};
      const position = str(style.position)?.toLowerCase();
      return position != null && position !== "absolute";
    });
  });
}

function vmlTextInline(value: unknown, baseStyle: LayoutTextStyle): LayoutInline[] {
  return vmlTextBlocks(value).flatMap((block, index, blocks) => [
    ...block.runs.map((run): LayoutInline => ({
      kind: "text",
      text: run.text,
      style: {
        ...baseStyle,
        ...(run.sizePx == null ? {} : { sizePx: run.sizePx }),
        ...(run.bold ? { bold: true } : {}),
        ...(run.italic ? { italic: true } : {}),
        ...(run.underline ? { underline: true } : {}),
        ...(run.color ? { color: run.color } : {}),
      },
    })),
    ...(index < blocks.length - 1 ? [{ kind: "break" as const }] : []),
  ]);
}
