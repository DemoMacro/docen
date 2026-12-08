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

  it("places assistants before regular reports and stacks an explicit side branch", () => {
    const { boxes, links } = smartArtBoxes(
      member("orgChart1", [
        node("Manager", [
          node("Direct report"),
          {
            text: "Assistant",
            role: "assistant",
            branch: "right",
            children: [node("First"), node("Second")],
          },
        ]),
      ]),
    );
    const [manager, assistant, first, second, direct] = boxes;
    expect(boxes.map((box) => box.text)).toEqual([
      "Manager",
      "Assistant",
      "First",
      "Second",
      "Direct report",
    ]);
    expect(assistant!.x).toBeLessThan(manager!.x);
    expect(first!.x).toBeGreaterThan(assistant!.x);
    expect(first!.x).toBe(second!.x);
    expect(second!.y).toBeGreaterThan(first!.y);
    expect(direct!.y).toBeGreaterThan(second!.y);
    expect(
      boxes.every(
        (box) =>
          box.x >= -1e-8 &&
          box.x + box.width <= 300 + 1e-8 &&
          box.y >= -1e-8 &&
          box.y + box.height <= 200 + 1e-8,
      ),
    ).toBe(true);
    expect(links).toHaveLength(4);
    expect(links).toContainEqual({
      x1: manager!.x + manager!.width / 2,
      y1: manager!.y + manager!.height,
      x2: assistant!.x + assistant!.width,
      y2: assistant!.y + assistant!.height / 2,
      bendY: assistant!.y + assistant!.height / 2,
    });
    for (const report of [first!, second!]) {
      const trunk = assistant!.x + assistant!.width / 2;
      expect(trunk).toBeLessThan(report.x);
      expect(links).toContainEqual({
        x1: trunk,
        y1: assistant!.y + assistant!.height,
        x2: report.x,
        y2: report.y + report.height / 2,
        bendY: report.y + report.height / 2,
      });
    }
  });

  it("routes the outer assistant above the inner assistant's box", () => {
    const { boxes, links } = smartArtBoxes(
      member("orgChart1", [
        node("Manager", [
          { text: "Outer left", role: "assistant" },
          { text: "Inner left", role: "assistant" },
          { text: "Right", role: "assistant" },
        ]),
      ]),
    );
    const [manager, outer, inner, right] = boxes;
    const trunk = manager!.x + manager!.width / 2;
    const bottom = manager!.y + manager!.height;
    expect(links).toEqual([
      { x1: trunk, y1: bottom, x2: outer!.x + outer!.width / 2, y2: outer!.y },
      {
        x1: trunk,
        y1: bottom,
        x2: inner!.x + inner!.width,
        y2: inner!.y + inner!.height / 2,
        bendY: inner!.y + inner!.height / 2,
      },
      {
        x1: trunk,
        y1: bottom,
        x2: right!.x,
        y2: right!.y + right!.height / 2,
        bendY: right!.y + right!.height / 2,
      },
    ]);
  });

  it("distributes hanging reports in two columns without overlapping boxes", () => {
    const { boxes } = smartArtBoxes(
      member("orgChart1", [
        { text: "Manager", branch: "hanging", children: [node("A"), node("B"), node("C")] },
      ]),
    );
    const [, first, second, third] = boxes;
    expect(first!.y).toBe(second!.y);
    expect(first!.x + first!.width).toBeLessThan(second!.x);
    expect(third!.y).toBeGreaterThan(first!.y);
  });

  it("uses the initial vertical arrangement for shallow branches below the root", () => {
    const { boxes } = smartArtBoxes(
      member("orgChart1", [
        node("Manager", [
          {
            text: "Assistant A",
            role: "assistant",
            branch: "initial",
            children: [node("A1"), node("A2")],
          },
          {
            text: "Assistant B",
            role: "assistant",
            branch: "initial",
            children: [node("B1", [node("B3")]), node("B2")],
          },
        ]),
      ]),
    );
    const positions = new Map(boxes.map((box) => [box.text, box]));
    expect(positions.get("A1")!.y).toBeLessThan(positions.get("A2")!.y);
    expect(positions.get("B1")!.y).toBe(positions.get("B2")!.y);
  });

  it("packs same-level reports without reserving a deep assistant's column on earlier rows", () => {
    const { boxes, links } = smartArtBoxes(
      member("orgChart1", [
        node("Director", [
          {
            text: "Assistant A",
            role: "assistant",
            branch: "initial",
            children: [node("A1"), node("A2")],
          },
          {
            text: "Assistant B",
            role: "assistant",
            branch: "initial",
            children: [
              node("B1", [node("Lead", [{ text: "Deputy", role: "assistant" }])]),
              node("B2"),
            ],
          },
        ]),
      ]),
    );
    const positions = new Map(boxes.map((box) => [box.text, box]));
    const director = positions.get("Director")!;
    const assistantA = positions.get("Assistant A")!;
    const assistantB = positions.get("Assistant B")!;
    const firstReport = positions.get("B1")!;
    const secondReport = positions.get("B2")!;
    const unit = director.width;
    expect(assistantA.y).toBe(assistantB.y);
    expect(positions.get("A1")!.x - assistantA.x).toBeCloseTo(unit * 0.65);
    expect(positions.get("A2")!.x).toBe(positions.get("A1")!.x);
    expect(secondReport.x - firstReport.x).toBeCloseTo(unit * 1.21);
    expect(assistantB.x).toBeCloseTo((firstReport.x + secondReport.x) / 2);
    expect(positions.get("Deputy")!.x).toBeLessThan(positions.get("Lead")!.x);
    expect(Math.min(...boxes.map((box) => box.y))).toBeCloseTo(0);
    expect(Math.max(...boxes.map((box) => box.y + box.height))).toBeCloseTo(200);
    expect(links).toHaveLength(boxes.length - 1);
  });

  it("separates neighboring branches when their lower rows extend towards each other", () => {
    const { boxes } = smartArtBoxes(
      member("orgChart1", [
        node("Director", [
          { text: "West", branch: "right", children: [node("West report")] },
          { text: "East", branch: "left", children: [node("East report")] },
        ]),
      ]),
    );
    const positions = new Map(boxes.map((box) => [box.text, box]));
    const west = positions.get("West report")!;
    const east = positions.get("East report")!;
    expect(east.x - west.x).toBeCloseTo(west.width * 1.21);
    expect(positions.get("East")!.x - positions.get("West")!.x).toBeGreaterThan(east.x - west.x);
  });
});
