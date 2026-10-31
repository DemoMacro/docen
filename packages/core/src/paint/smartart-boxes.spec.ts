import type { LayoutSmartArtNode } from "@docen/layout";
import { describe, expect, it } from "vitest";

import { smartArtBoxes } from "./smartart-boxes";

const node = (text: string, children?: readonly LayoutSmartArtNode[]): LayoutSmartArtNode => ({
  text,
  ...(children ? { children } : {}),
});

const member = (layout: string, nodes: readonly LayoutSmartArtNode[]) => ({
  kind: "smartArt" as const,
  x: 0,
  y: 0,
  width: 300,
  height: 200,
  layout,
  nodes,
});

describe("smartArtBoxes", () => {
  it("lays the default family out as a vertical list", () => {
    const { boxes } = smartArtBoxes(member("default", [node("A"), node("B")]));
    expect(boxes.map((box) => box.text)).toEqual(["A", "B"]);
    expect(boxes[1]!.y).toBeGreaterThan(boxes[0]!.y);
    expect(boxes[1]!.x).toBe(boxes[0]!.x);
  });

  it("flattens nested list nodes into sibling boxes", () => {
    const { boxes } = smartArtBoxes(member("pList2", [node("Parent", [node("Child")])]));
    expect(boxes.map((box) => box.text)).toEqual(["Parent", "• Child"]);
    expect(boxes[1]!.y).toBeGreaterThan(boxes[0]!.y);
  });
});
