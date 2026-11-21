// @vitest-environment happy-dom
import "./walk.setup";
import { EMU_PER_PX } from "@docen/layout";
import type { SlideChild } from "@office-open/pptx";
import { describe, expect, it } from "vitest";

import { IDENTITY } from "./geometry";
import { memberAt, memberByPath, offsetMemberByPath, childMembers } from "./walk";

describe("group member transforms", () => {
  it("preserves the source child path through alternate-content projection", () => {
    const child: SlideChild = {
      group: {
        x: 0,
        y: 0,
        width: 100 * EMU_PER_PX,
        height: 100 * EMU_PER_PX,
        childOffsetX: 0,
        childOffsetY: 0,
        childExtentWidth: 100 * EMU_PER_PX,
        childExtentHeight: 100 * EMU_PER_PX,
        children: [
          {
            alternateContent: {
              choices: [
                {
                  requires: "p14",
                  child: {
                    shape: {
                      x: 10 * EMU_PER_PX,
                      y: 20 * EMU_PER_PX,
                      width: 30 * EMU_PER_PX,
                      height: 40 * EMU_PER_PX,
                    },
                  },
                },
              ],
            },
          },
        ],
      },
    } as SlideChild;

    expect(childMembers([child], IDENTITY, [])[0]).toMatchObject({
      sourceChildIndex: 0,
      childPath: [0, 0],
    });
  });

  it("hits nested members after the parent group scales child coordinates", () => {
    const child: SlideChild = {
      group: {
        x: 0,
        y: 0,
        width: 400 * EMU_PER_PX,
        height: 300 * EMU_PER_PX,
        childOffsetX: 0,
        childOffsetY: 0,
        childExtentWidth: 200 * EMU_PER_PX,
        childExtentHeight: 150 * EMU_PER_PX,
        children: [
          {
            group: {
              x: 50 * EMU_PER_PX,
              y: 40 * EMU_PER_PX,
              width: 100 * EMU_PER_PX,
              height: 75 * EMU_PER_PX,
              childOffsetX: 0,
              childOffsetY: 0,
              childExtentWidth: 100 * EMU_PER_PX,
              childExtentHeight: 75 * EMU_PER_PX,
              children: [
                {
                  shape: {
                    x: 10 * EMU_PER_PX,
                    y: 10 * EMU_PER_PX,
                    width: 20 * EMU_PER_PX,
                    height: 10 * EMU_PER_PX,
                    properties: { geometry: "rect" },
                  },
                },
              ],
            },
          },
        ],
      },
    };
    const projected = childMembers([child], IDENTITY, [])[0]!;
    const center = { x: projected.x + projected.width / 2, y: projected.y + projected.height / 2 };

    expect(memberAt(child, center.x, center.y)?.path).toEqual([0, 0]);
  });

  it("hits a group line within a pointer tolerance", () => {
    const child: SlideChild = {
      group: {
        x: 0,
        y: 0,
        width: 100 * EMU_PER_PX,
        height: 100 * EMU_PER_PX,
        childOffsetX: 0,
        childOffsetY: 0,
        childExtentWidth: 100 * EMU_PER_PX,
        childExtentHeight: 100 * EMU_PER_PX,
        children: [
          {
            line: {
              x1: 10 * EMU_PER_PX,
              y1: 50 * EMU_PER_PX,
              x2: 90 * EMU_PER_PX,
              y2: 50 * EMU_PER_PX,
            },
          },
        ],
      },
    } as SlideChild;

    expect(memberAt(child, 50, 55)?.path).toEqual([0]);
    expect(memberAt(child, 50, 57)).toBeNull();
  });

  it("keeps hit and move coordinates through nested rotated, mirrored groups", () => {
    const child: SlideChild = {
      group: {
        x: 0,
        y: 0,
        width: 400 * EMU_PER_PX,
        height: 300 * EMU_PER_PX,
        childOffsetX: 0,
        childOffsetY: 0,
        childExtentWidth: 400 * EMU_PER_PX,
        childExtentHeight: 300 * EMU_PER_PX,
        flipHorizontal: true,
        rotation: 30,
        children: [
          {
            group: {
              x: 50 * EMU_PER_PX,
              y: 40 * EMU_PER_PX,
              width: 200 * EMU_PER_PX,
              height: 150 * EMU_PER_PX,
              childOffsetX: 0,
              childOffsetY: 0,
              childExtentWidth: 100 * EMU_PER_PX,
              childExtentHeight: 75 * EMU_PER_PX,
              flipVertical: true,
              rotation: 45,
              children: [
                {
                  shape: {
                    x: 20 * EMU_PER_PX,
                    y: 15 * EMU_PER_PX,
                    width: 20 * EMU_PER_PX,
                    height: 10 * EMU_PER_PX,
                    properties: { geometry: "rect" },
                  },
                },
              ],
            },
          },
        ],
      },
    };
    const projected = childMembers([child], IDENTITY, [])[0]!;
    const center = { x: projected.x + projected.width / 2, y: projected.y + projected.height / 2 };

    expect(memberAt(child, center.x, center.y)?.path).toEqual([0, 0]);
    expect(memberByPath(child, [0, 0])).toMatchObject({
      x: projected.x,
      y: projected.y,
      width: projected.width,
      height: projected.height,
    });

    offsetMemberByPath(child, [0, 0], 12, -7);
    const moved = childMembers([child], IDENTITY, [])[0]!;
    expect(moved.x).toBeCloseTo(projected.x + 12, 4);
    expect(moved.y).toBeCloseTo(projected.y - 7, 4);
  });
});
