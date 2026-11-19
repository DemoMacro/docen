// @vitest-environment happy-dom
import type { IGroup } from "leafer-ui";
import { describe, expect, it } from "vitest";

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

const { Group, Rect, Text } = await import("leafer-ui");
const { paintSmartArt } = await import("./smartart");

function childrenOf(tree: IGroup): unknown[] {
  return [...(tree.children ?? [])];
}

describe("paintSmartArt", () => {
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
          preset: "roundRect",
        },
      ],
    });

    const children = childrenOf(tree);
    expect(children).toHaveLength(2);
    expect(children[0]).toBeInstanceOf(Rect);
    expect((children[0] as { x: number; y: number; fill: string }).x).toBe(11);
    expect((children[0] as { x: number; y: number; fill: string }).y).toBe(22);
    expect((children[0] as { x: number; y: number; fill: string }).fill).toBe("#123456");
    expect(children[1]).toBeInstanceOf(Text);
    expect((children[1] as { text: string }).text).toBe("cached");
  });
});
