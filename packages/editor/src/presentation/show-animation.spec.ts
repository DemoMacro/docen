// @vitest-environment node

import type { SlideAnimation, SlideChild } from "@docen/pptx";
import { describe, expect, it } from "vitest";

import { findShowAnimationSource } from "./show-animation";

const shape = (id: number, name: string): SlideChild => ({
  shape: { id, name, x: 0, y: 0, width: 100, height: 100 },
});

describe("show animation targets", () => {
  it("finds nested group members by id and keeps their path", () => {
    const children: SlideChild[] = [
      {
        group: {
          id: 1,
          name: "Group 1",
          x: 0,
          y: 0,
          width: 200,
          height: 100,
          children: [{ group: { children: [shape(7, "Nested shape")] } }],
        },
      },
    ];
    const group = children[0];
    if (!group || !("group" in group)) throw new Error("test group missing");
    const nestedGroup = group.group.children?.[0];
    if (!nestedGroup || !("group" in nestedGroup)) throw new Error("test nested group missing");
    const nestedShape = nestedGroup.group.children?.[0];
    if (!nestedShape) throw new Error("test nested shape missing");
    const result = findShowAnimationSource(children, { shapeId: 7 } as SlideAnimation);
    expect(result).toMatchObject({ rootIndex: 0, path: [0, 0], child: nestedShape });
  });

  it("prefers shape ids and resolves names recursively", () => {
    const children = [{ group: { children: [shape(8, "Target")] } } satisfies SlideChild];
    expect(
      findShowAnimationSource(children, { shapeName: "Target" } as SlideAnimation)?.path,
    ).toEqual([0]);
    expect(
      findShowAnimationSource(children, { shapeId: 8, shapeName: "Wrong" } as SlideAnimation)?.path,
    ).toEqual([0]);
  });
});
