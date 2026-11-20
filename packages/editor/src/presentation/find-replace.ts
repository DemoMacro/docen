import type { PresentationOptions, TextRunOptions } from "@docen/pptx";

import { childRunGroupsOf } from "./commands";

export interface PresentationTextSegment {
  run: TextRunOptions;
  start: number;
  length: number;
}

export interface PresentationTextHit {
  slide: number;
  child: number;
  member?: number[];
  segments: PresentationTextSegment[];
}

export interface PresentationTextEdit {
  run: TextRunOptions;
  before: string;
  after: string;
}

export function scanPresentationText(
  presentation: PresentationOptions | null,
  query: string,
  caseSensitive: boolean,
): PresentationTextHit[] {
  const needle = caseSensitive ? query : query.toLowerCase();
  const hits: PresentationTextHit[] = [];
  if (!needle) return hits;
  presentation?.slides?.forEach((slide, slideIndex) => {
    (slide.children ?? []).forEach((child, childIndex) => {
      for (const entries of childRunGroupsOf(child)) {
        const text = entries.map(({ run }) => run.text ?? "").join("");
        const hay = caseSensitive ? text : text.toLowerCase();
        for (let at = hay.indexOf(needle); at >= 0; at = hay.indexOf(needle, at + needle.length)) {
          const segments: PresentationTextSegment[] = [];
          let offset = 0;
          for (const entry of entries) {
            const runText = entry.run.text ?? "";
            const start = Math.max(0, at - offset);
            const end = Math.min(runText.length, at + needle.length - offset);
            if (start < end) segments.push({ run: entry.run, start, length: end - start });
            offset += runText.length;
            if (offset >= at + needle.length) break;
          }
          hits.push({
            slide: slideIndex,
            child: childIndex,
            ...(entries[0]?.member ? { member: entries[0].member } : {}),
            segments,
          });
        }
      }
    });
  });
  return hits;
}

export function replacePresentationText(
  hits: readonly PresentationTextHit[],
  replacement: string,
): PresentationTextEdit[] {
  const edits = new Map<TextRunOptions, PresentationTextEdit>();
  for (const hit of [...hits].reverse()) {
    const first = hit.segments[0];
    const last = hit.segments.at(-1);
    if (!first || !last) continue;
    if (first.run === last.run) {
      const text = first.run.text ?? "";
      first.run.text =
        text.slice(0, first.start) + replacement + text.slice(first.start + first.length);
      edits.set(first.run, {
        run: first.run,
        before: edits.get(first.run)?.before ?? text,
        after: first.run.text,
      });
      continue;
    }
    for (let index = hit.segments.length - 1; index >= 0; index--) {
      const segment = hit.segments[index]!;
      const text = segment.run.text ?? "";
      const next =
        index === 0
          ? text.slice(0, segment.start) + replacement + text.slice(segment.start + segment.length)
          : text.slice(0, segment.start) + text.slice(segment.start + segment.length);
      segment.run.text = next;
      edits.set(segment.run, {
        run: segment.run,
        before: edits.get(segment.run)?.before ?? text,
        after: next,
      });
    }
  }
  return [...edits.values()];
}
