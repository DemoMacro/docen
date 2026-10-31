// Legacy p:controls project through their VML fallback's picture payload.
// WMF/EMF carriers replay as drawing members, so control labels remain real
// selectable text instead of an invisible bitmap-sized box.

import type { LayoutBlock, LayoutDrawingMember, LayoutTextStyle } from "@docen/layout";
import type { PictureOptions } from "@office-open/pptx";
import {
  emfPlusMembers,
  wmfMembers,
  type MetafileMember,
  type MetafileTextRun,
} from "leafer-x-metafile";

import { emuOf, type Xform } from "./geometry";
import type { ProjectedSlideMember } from "./walk";

interface ControlOptions {
  alternateContent?: {
    choice: { picture?: PictureOptions };
    fallback?: { picture?: PictureOptions };
  };
  picture?: PictureOptions;
}

function dataOf(data: unknown): Uint8Array | undefined {
  if (data instanceof Uint8Array) return data;
  if (typeof data !== "string") return undefined;
  const comma = data.indexOf(",");
  const payload = data.startsWith("data:") && comma >= 0 ? data.slice(comma + 1) : data;
  let binary = "";
  for (let index = 0; index < payload.length; index += 0x8000) {
    binary += String.fromCharCode(
      ...Array.from(payload.slice(index, index + 0x8000), (character) => character.charCodeAt(0)),
    );
  }
  return Uint8Array.from(atob(payload), (character) => character.charCodeAt(0));
}

function styleOf(run: MetafileTextRun): LayoutTextStyle {
  return {
    family: run.family ?? "",
    sizePx: run.sizePx,
    ...(run.color ? { color: run.color } : {}),
    ...(run.bold ? { bold: true } : {}),
    ...(run.italic ? { italic: true } : {}),
    ...(run.letterSpacingPx ? { letterSpacingPx: run.letterSpacingPx } : {}),
  };
}

function blockOf(run: MetafileTextRun): LayoutBlock {
  return { kind: "paragraph", inline: [{ kind: "text", text: run.text, style: styleOf(run) }] };
}

function memberOf(member: MetafileMember): LayoutDrawingMember {
  if (member.kind === "textBox") {
    return {
      kind: "textBox",
      x: member.x,
      y: member.y,
      width: member.width,
      height: member.height,
      ...(member.nowrap ? { nowrap: true } : {}),
      ...(member.insets ? { insets: member.insets } : {}),
      ...(member.rotation ? { rotation: member.rotation } : {}),
      blocks: member.runs.map(blockOf),
    };
  }
  return member;
}

function pictureOf(control: ControlOptions): PictureOptions | undefined {
  if (control.picture) return control.picture;
  const alternate = control.alternateContent;
  return alternate?.choice.picture ?? alternate?.fallback?.picture;
}

function replayOf(
  pic: PictureOptions,
  width: number,
  height: number,
): MetafileMember[] | undefined {
  const bytes = dataOf(pic.data);
  if (!bytes) return undefined;
  return emfPlusMembers(bytes, width, height) ?? wmfMembers(bytes, width, height);
}

export function controlMembers(
  controls: readonly ControlOptions[],
  t: Xform,
): ProjectedSlideMember[] {
  return controls.flatMap((control): ProjectedSlideMember[] => {
    const pic = pictureOf(control);
    if (!pic) return [];
    const x = t.sx * emuOf(pic.x) + t.dx;
    const y = t.sy * emuOf(pic.y) + t.dy;
    const width = t.sx * emuOf(pic.width);
    const height = t.sy * emuOf(pic.height);
    const replay = replayOf(pic, width, height);
    if (replay?.length) {
      return replay.map((member) => {
        const projected = memberOf(member);
        return {
          ...projected,
          x: x + projected.x,
          y: y + projected.y,
        } as ProjectedSlideMember;
      });
    }
    const src = typeof pic.data === "string" ? pic.data : undefined;
    return src ? [{ kind: "picture", x, y, width, height, src }] : [];
  });
}
