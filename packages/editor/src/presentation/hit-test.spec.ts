// @vitest-environment happy-dom
import { EMU_PER_PX } from "@docen/layout";
import type { SlideOptions } from "@docen/pptx";
import { describe, expect, it } from "vitest";

import {
  captureGeometry,
  hitSlide,
  offsetChild,
  presentationOwnsKeyboardEvent,
  projectedMemberAt,
  resizeChild,
  restoreGeometry,
  rotateChild,
  flipChild,
  slideHits,
} from "./hit-test";

const px = (v: number): number => Math.round(v * EMU_PER_PX);

describe("slideHits", () => {
  it("builds boxes for every paintable variant", () => {
    const slide: SlideOptions = {
      children: [
        { shape: { x: px(10), y: px(20), width: px(100), height: px(50) } },
        {
          line: { x1: px(0), y1: px(30), x2: px(40), y2: px(10) },
        },
        { picture: { x: px(5), y: px(5), width: px(8), height: px(8), data: "", type: "png" } },
        {
          table: {
            x: px(1),
            y: px(2),
            width: px(60),
            height: px(30),
            rows: [],
          },
        },
        {
          video: {
            x: px(8),
            y: px(6),
            width: px(50),
            height: px(30),
            data: new Uint8Array(),
            type: "mp4",
          },
        },
        {
          ole: {
            x: px(12),
            y: px(14),
            width: px(64),
            height: px(32),
            embed: { data: new Uint8Array() },
            iconImage: { data: "", type: "png" },
          },
        },
        // Unpainted variants contribute no hit box.
        { smartart: { x: px(3), y: px(4), width: px(70), height: px(40), nodes: [] } },
      ],
    } as unknown as SlideOptions;
    const hits = slideHits(slide);
    expect(hits.map((h) => h.child)).toEqual([0, 1, 2, 3, 4, 5, 6]);
    expect(hits[0]!.box).toEqual({ x: 10, y: 20, width: 100, height: 50 });
    expect(hits[4]!.box).toEqual({ x: 8, y: 6, width: 50, height: 30 });
    expect(hits[5]!.box).toEqual({ x: 12, y: 14, width: 64, height: 32 });
    expect(hits[6]!.box).toEqual({ x: 3, y: 4, width: 70, height: 40 });
    // A line's box spans its endpoints' bounding rectangle.
    expect(hits[1]!.box).toEqual({ x: 0, y: 10, width: 40, height: 20 });
  });
});

describe("hitSlide", () => {
  const slide: SlideOptions = {
    children: [
      { shape: { x: px(0), y: px(0), width: px(100), height: px(100) } },
      { shape: { x: px(50), y: px(50), width: px(100), height: px(100) } },
    ],
  } as SlideOptions;

  it("returns the topmost (latest) child under the point", () => {
    expect(hitSlide(slideHits(slide), 75, 75)).toBe(1);
    expect(hitSlide(slideHits(slide), 25, 25)).toBe(0);
  });

  it("misses outside every box", () => {
    expect(hitSlide(slideHits(slide), 200, 200)).toBe(-1);
  });

  it("uses a rotated box rather than its axis-aligned bounds", () => {
    const rotated: SlideOptions = {
      children: [{ shape: { x: px(0), y: px(0), width: px(100), height: px(20), rotation: 90 } }],
    } as SlideOptions;
    const hits = slideHits(rotated);

    expect(hitSlide(hits, 90, 10)).toBe(-1);
    expect(hitSlide(hits, 50, 50)).toBe(0);
  });

  it("hits a thick line within half its projected stroke width", () => {
    const slide = {
      children: [{ line: { x1: px(0), y1: px(0), x2: px(100), y2: px(0) } }],
    } as SlideOptions;
    const members = [
      {
        kind: "path",
        x: 0,
        y: 0,
        width: 100,
        height: 0,
        d: "M 0 0 L 100 0",
        sourceChildIndex: 0,
        line: { px: 20 },
      },
    ] as never;
    expect(hitSlide(slideHits(slide, members), 50, 9)).toBe(0);
    expect(hitSlide(slideHits(slide, members), 50, 11)).toBe(-1);
  });

  it("resolves projected members by source address, not repeated geometry", () => {
    const members = [
      { sourceChildIndex: 0, childPath: undefined },
      { sourceChildIndex: 1, childPath: undefined },
      { sourceChildIndex: 2, childPath: [2, 0] },
    ] as never;
    expect(projectedMemberAt(members, 1)).toBe(members[1]);
    expect(projectedMemberAt(members, 2, [0])).toBe(members[2]);
  });

  it("limits global keyboard ownership to the focused shadow editor", () => {
    const editor = document.createElement("div");
    const other = document.createElement("div");
    const root = editor.attachShadow({ mode: "open" });
    const input = document.createElement("input");
    root.append(input);
    document.body.append(editor, other);
    input.focus();
    const event = new KeyboardEvent("keydown", { bubbles: true, composed: true });
    input.dispatchEvent(event);
    expect(presentationOwnsKeyboardEvent(event, editor)).toBe(true);
    expect(presentationOwnsKeyboardEvent(event, other)).toBe(false);
    editor.remove();
    other.remove();
  });
});

describe("offsetChild", () => {
  it("shifts transform children in EMU", () => {
    const child = { shape: { x: px(10), y: px(20), width: px(30), height: px(40) } };
    offsetChild(child, 5, -8);
    expect(child.shape.x).toBe(px(15));
    expect(child.shape.y).toBe(px(12));
    expect(child.shape.width).toBe(px(30));
  });

  it("shifts line endpoints together", () => {
    const child = { line: { x1: px(0), y1: px(10), x2: px(50), y2: px(30) } };
    offsetChild(child, 100, 0);
    expect(child.line.x1).toBe(px(100));
    expect(child.line.x2).toBe(px(150));
    expect(child.line.y1).toBe(px(10));
  });

  it("edits the renderable alternate-content branch", () => {
    const child = {
      alternateContent: {
        choices: [
          {
            requires: "future",
            child: { shape: { x: px(10), y: px(20), width: px(30), height: px(40) } },
          },
        ],
      },
    } as never;
    offsetChild(child, 5, -8);
    const shape = (
      child as { alternateContent: { choices: { child: { shape: Record<string, number> } }[] } }
    ).alternateContent.choices[0]!.child.shape;
    expect(shape.x).toBe(px(15));
    expect(shape.y).toBe(px(12));
  });
});

describe("resizeChild", () => {
  it("rewrites the transform box", () => {
    const child = { shape: { x: px(0), y: px(0), width: px(10), height: px(10) } };
    resizeChild(child, { x: 5, y: 6, width: 70, height: 80 });
    expect(child.shape.x).toBe(px(5));
    expect(child.shape.width).toBe(px(70));
  });

  it("keeps a line's corner direction", () => {
    // The segment runs bottom-left → top-right; resizing must preserve that.
    const child = { line: { x1: px(0), y1: px(100), x2: px(50), y2: px(0) } };
    resizeChild(child, { x: 10, y: 20, width: 200, height: 60 });
    expect(child.line.x1).toBe(px(10));
    expect(child.line.y1).toBe(px(80)); // 20 + 60 — still the lower corner
    expect(child.line.x2).toBe(px(210));
    expect(child.line.y2).toBe(px(20));
  });

  it("scales a table's declared grid with the frame", () => {
    const child = {
      table: {
        x: px(0),
        y: px(0),
        width: px(30),
        height: px(30),
        columnWidths: [px(20), px(10)],
        rows: [
          { height: px(10), cells: [{ text: "a" }, { text: "b" }] },
          { height: px(20), cells: [{ text: "c" }, { text: "d" }] },
        ],
      },
    } as never;
    resizeChild(child, { x: 5, y: 6, width: 90, height: 90 });
    const table = (child as { table: Record<string, any> }).table;
    expect(table.x).toBe(px(5));
    expect(table.y).toBe(px(6));
    expect(table.width).toBe(px(90));
    expect(table.height).toBe(px(90));
    expect(table.columnWidths).toEqual([px(60), px(30)]);
    expect(table.rows.map((row: { height: unknown }) => row.height)).toEqual([px(30), px(60)]);
  });

  it("sees an alternate-content branch for hit testing", () => {
    const slide = {
      children: [
        {
          alternateContent: {
            choices: [
              {
                requires: "shape",
                child: { shape: { x: px(1), y: px(2), width: px(30), height: px(40) } },
              },
            ],
          },
        },
      ],
    } as never;
    expect(slideHits(slide)).toEqual([
      { child: 0, box: { x: 1, y: 2, width: 30, height: 40 }, rotation: 0 },
    ]);
  });
});

describe("rotateChild", () => {
  it("accumulates a transform child's spin", () => {
    const child = { shape: { x: px(0), y: px(0), width: px(10), height: px(10), rotation: 30 } };
    rotateChild(child, 15);
    expect(child.shape.rotation).toBe(45);
    rotateChild(child, -100);
    expect(child.shape.rotation).toBe(-55);
  });

  it("spins a line's endpoints around the box center", () => {
    // A horizontal segment through its bounding box center: a 180° sweep
    // swaps the endpoints.
    const child = { line: { x1: px(0), y1: px(10), x2: px(100), y2: px(10) } };
    rotateChild(child, 180);
    expect(child.line.x1).toBe(px(100));
    expect(child.line.y1).toBe(px(10));
    expect(child.line.x2).toBe(px(0));
    expect(child.line.y2).toBe(px(10));
  });

  it("never spins the spin-less frames", () => {
    // Table/chart frames carry no a:xfrm @rot — the gesture must not invent
    // the field.
    const child = { table: { x: px(0), y: px(0), width: px(10), height: px(10), rows: [] } };
    rotateChild(child, 45);
    expect("rotation" in child.table).toBe(false);
    const ole = { ole: { x: px(0), y: px(0), width: px(10), height: px(10) } };
    rotateChild(ole, 45);
    expect("rotation" in ole.ole).toBe(false);
  });

  it("captures and restores the spin", () => {
    const child = { shape: { x: px(0), y: px(0), width: px(10), height: px(10), rotation: 45 } };
    const snap = captureGeometry(child);
    rotateChild(child, 15);
    restoreGeometry(child, snap);
    expect(child.shape.rotation).toBe(45);
  });
});

describe("flipChild", () => {
  it("toggles the requested shape transform without changing other geometry", () => {
    const child = {
      shape: { x: px(2), y: px(3), width: px(10), height: px(12), flipHorizontal: true },
    };
    flipChild(child, "horizontal");
    flipChild(child, "vertical");
    expect(child.shape).toMatchObject({
      x: px(2),
      y: px(3),
      width: px(10),
      height: px(12),
      flipHorizontal: false,
      flipVertical: true,
    });
  });

  it("does not add flip transforms to unsupported frame types", () => {
    const child = { table: { x: px(0), y: px(0), width: px(10), height: px(10), rows: [] } };
    flipChild(child, "horizontal");
    expect("flipHorizontal" in child.table).toBe(false);
  });
});
