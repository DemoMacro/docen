// @vitest-environment happy-dom
import { describe, expect, it } from "vitest";

import { presetShapePaths } from "../geometry/preset-shape";

Object.defineProperty(globalThis, "CanvasRenderingContext2D", {
  value: class {},
  configurable: true,
});
Object.defineProperty(globalThis, "Path2D", { value: class {}, configurable: true });
Object.defineProperty(HTMLCanvasElement.prototype, "getContext", {
  value: () => ({
    setTransform: () => undefined,
    measureText: (text: string) => ({ width: text.length * 7 }),
  }),
  configurable: true,
});

const { Group } = await import("leafer-ui");
const { paintSmartArt } = await import("./smartart");

describe("paintSmartArt", () => {
  it("paints an inset rectangle and its four faces inside the layout bounds", () => {
    const tree = new Group();
    paintSmartArt(tree, {
      kind: "smartArt",
      x: 10,
      y: 20,
      width: 100,
      height: 50,
      layout: "orgChart1",
      nodes: [{ text: "Inset", fill: "4472C4", bevel: { width: 8, depth: 2 } }],
    });

    const children = tree.children ?? [];
    expect(children.map((child) => child.tag)).toEqual([
      "Rect",
      "Path",
      "Path",
      "Path",
      "Path",
      "Text",
    ]);
    expect(children[0]).toMatchObject({
      x: 10,
      y: 20,
      width: 100,
      height: 50,
      fill: { type: "linear" },
    });
    expect(children[1]).toMatchObject({ x: 10, y: 20, path: "M 0 0 L 100 0 L 92 8 L 8 8 Z" });
    expect(children[5]).toMatchObject({ text: "Inset" });
  });

  it("paints the authoritative drawing cache instead of rebuilding fallback boxes", () => {
    const tree = new Group();
    paintSmartArt(tree, {
      kind: "smartArt",
      x: 10,
      y: 20,
      width: 300,
      height: 200,
      nodes: [{ text: "fallback" }],
      drawingShapes: [
        {
          x: 1,
          y: 2,
          width: 100,
          height: 50,
          text: "cached",
          fill: "123456",
          textColor: "FFFFFF",
          lineColor: null,
          preset: "roundRect",
        },
      ],
    });

    const children = tree.children ?? [];
    expect(children).toHaveLength(2);
    expect(children[0]).toMatchObject({
      tag: "Path",
      x: 11,
      y: 22,
      fill: "#123456",
      path: presetShapePaths("roundRect", 100, 50)?.[0]?.d,
    });
    expect(children[0]?.stroke).toBeUndefined();
    expect(children[1]).toMatchObject({ tag: "Text", text: "cached" });
  });

  it("paints all three cube faces using the Office path shade blends", () => {
    const tree = new Group();
    paintSmartArt(tree, {
      kind: "smartArt",
      x: 0,
      y: 0,
      width: 100,
      height: 100,
      nodes: [],
      drawingShapes: [
        {
          x: 0,
          y: 0,
          width: 100,
          height: 100,
          fill: "80808080",
          lineColor: null,
          text: "",
          preset: "cube",
        },
      ],
    });
    expect(tree.children?.map((child) => child.fill)).toEqual([
      "#80808080",
      "#67676780",
      "#99999980",
    ]);
  });
});
