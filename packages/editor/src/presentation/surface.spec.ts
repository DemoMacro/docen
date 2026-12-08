// @vitest-environment happy-dom

import { EMU_PER_PX } from "@docen/layout";
import { projectPresentation, type ProjectedPresentation } from "@docen/pptx";
import { describe, expect, it, vi } from "vite-plus/test";

import { SlideSurface } from "./surface";

vi.mock("leafer-ui", async (importOriginal) => {
  const leafer = await importOriginal<typeof import("leafer-ui")>();
  return {
    ...leafer,
    App: class {
      readonly tree = new leafer.Group();

      constructor({ view }: { view: HTMLElement }) {
        view.append(view.ownerDocument.createElement("canvas"));
      }

      destroy(): void {
        this.tree.destroy();
      }
    },
  };
});

const presentation: ProjectedPresentation = {
  widthPx: 320,
  heightPx: 180,
  slides: [
    { children: [], members: [] },
    { children: [], members: [] },
  ],
};

describe("SlideSurface", () => {
  it("keeps the canvas and untouched slide on an incremental repaint and cleans up its mount", () => {
    const host = document.createElement("div");
    const overlay = document.createElement("div");
    host.append(overlay);
    const surface = new SlideSurface(host);
    surface.render(presentation, 1);
    const canvas = host.querySelector("canvas");
    const untouched = surface.slide(1);
    expect(canvas).not.toBeNull();
    expect(untouched?.y).toBe(228);

    surface.render(
      {
        ...presentation,
        slides: [
          { children: [], members: [], background: { kind: "solid", color: "FF0000" } },
          presentation.slides[1]!,
        ],
      },
      1,
      0,
    );
    expect(host.querySelector("canvas")).toBe(canvas);
    expect(surface.slide(1)).toBe(untouched);

    surface.destroy();
    expect([...host.children]).toEqual([overlay]);
    surface.render(presentation, 1);
    expect(host.querySelectorAll("canvas")).toHaveLength(1);
    surface.destroy();
  });

  it("keeps the thumbnail gap fixed in screen pixels as the deck scales", () => {
    const host = document.createElement("div");
    const surface = new SlideSurface(host, "thumbnails");
    surface.render(presentation, 0.5);
    expect(host.style.height).toBe("192px");
    expect(surface.slide(1)?.y).toBe(204);
    surface.setScale(0.25);
    expect(host.style.height).toBe("102px");
    expect(surface.slide(1)?.y).toBe(228);
    vi.spyOn(host, "getBoundingClientRect").mockReturnValue(new DOMRect(30, 10, 80, 102));
    expect(surface.pointAt(50, 60)).toBeNull();
    expect(surface.pointAt(50, 72)).toEqual({ slide: 1, x: 80, y: 20 });
    surface.destroy();
  });

  it("maps browser coordinates to the same slide frames used by the painter", () => {
    const host = document.createElement("div");
    vi.spyOn(host, "getBoundingClientRect").mockReturnValue(new DOMRect(80, -30, 480, 648));
    const surface = new SlideSurface(host);
    surface.render(presentation, 1.5);

    expect(surface.frame(1)).toEqual({ left: 80, top: 312, width: 320, height: 180, scale: 1.5 });
    expect(surface.pointAt(110, 327)).toEqual({ slide: 1, x: 20, y: 10 });
    expect(surface.pointAt(110, 0)).toBeNull();
    expect(surface.pointAt(110, 300)).toBeNull();
    expect(surface.pointAt(110, 582)).toBeNull();
    expect(surface.pointAt(560, 327)).toBeNull();
    surface.destroy();
    expect(surface.pointAt(110, 327)).toBeNull();
  });

  it("finds visible source children through empty space inside a group", () => {
    const measure = (value: number): number => value * EMU_PER_PX;
    const host = document.createElement("div");
    const surface = new SlideSurface(host);
    surface.render(
      projectPresentation({
        slides: [
          {
            children: [
              { shape: { width: measure(100), height: measure(100) } },
              {
                group: {
                  width: measure(100),
                  height: measure(100),
                  children: [{ shape: { width: measure(20), height: measure(20) } }],
                },
              },
            ],
          },
        ],
      }),
      1,
    );

    expect(surface.hitTest({ slide: 0, x: 50, y: 50 })).toBe(0);
    expect(surface.hitTest({ slide: 0, x: 50, y: 50 }, 1)).toBe(1);
    expect(surface.hitTest({ slide: 0, x: 10, y: 10 })).toBe(1);
    expect(surface.hitTest({ slide: 1, x: 10, y: 10 })).toBe(-1);
    surface.destroy();
  });
});
