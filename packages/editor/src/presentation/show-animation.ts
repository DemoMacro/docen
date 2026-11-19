import type { SlideAnimation, SlideChild } from "@docen/pptx";

import { nonVisualOf } from "./commands";

export interface ShowAnimationSource {
  rootIndex: number;
  path: number[];
  child: SlideChild;
}

export function findShowAnimationSource(
  children: readonly SlideChild[],
  entry: SlideAnimation,
): ShowAnimationSource | null {
  const matches = (child: SlideChild): boolean => {
    const surface = nonVisualOf(child);
    if (!surface) return false;
    if (entry.shapeId !== undefined && surface.id === entry.shapeId) return true;
    return (
      entry.shapeId === undefined &&
      entry.shapeName !== undefined &&
      surface.name === entry.shapeName
    );
  };

  const visit = (
    child: SlideChild,
    rootIndex: number,
    path: number[],
  ): ShowAnimationSource | null => {
    if (matches(child)) return { rootIndex, path, child };
    if (!("group" in child)) return null;
    for (const [index, nested] of (child.group.children ?? []).entries()) {
      const found = visit(nested, rootIndex, [...path, index]);
      if (found) return found;
    }
    return null;
  };

  for (const [rootIndex, child] of children.entries()) {
    const found = visit(child, rootIndex, []);
    if (found) return found;
  }
  return null;
}
