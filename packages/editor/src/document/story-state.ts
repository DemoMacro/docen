import type { StoryKind } from "./canvas/edit-bridge";

/** Resolve a furniture story's page after the document has reflowed. */
export function storyAnchorPageAfterLayout(
  previousSectionOfPage: readonly number[],
  nextSectionOfPage: readonly number[],
  sectionIndex: number,
  previousPage: number,
): number {
  const previousStart = previousSectionOfPage.indexOf(sectionIndex);
  const previousOffset =
    previousStart >= 0 &&
    previousPage >= previousStart &&
    previousSectionOfPage[previousPage] === sectionIndex
      ? previousPage - previousStart
      : 0;
  const nextStart = nextSectionOfPage.indexOf(sectionIndex);
  if (nextStart < 0) return Math.max(0, Math.min(previousPage, nextSectionOfPage.length - 1));
  let nextEnd = nextStart + 1;
  while (nextEnd < nextSectionOfPage.length && nextSectionOfPage[nextEnd] === sectionIndex)
    nextEnd++;
  return nextStart + Math.min(previousOffset, nextEnd - nextStart - 1);
}

export function storyStatusLocation(
  anchorPage: number,
  sectionIndex: number,
): {
  page: number;
  section: number;
} {
  return { page: anchorPage + 1, section: sectionIndex + 1 };
}

export function pageNumberStoryKind(
  activeStory: StoryKind | null,
  placement: string,
): { active: boolean; kind: StoryKind } {
  if (activeStory) return { active: true, kind: activeStory };
  return {
    active: false,
    kind: placement.startsWith("page-top") ? "header" : "footer",
  };
}
