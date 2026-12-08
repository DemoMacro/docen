// @vitest-environment happy-dom

import { describe, expect, it, vi } from "vite-plus/test";

import { ShapeDrawer } from "./shape-drawer";

describe("ShapeDrawer", () => {
  it("anchors the preview and saved geometry to a zoomed slide with an offset", () => {
    const surface = document.createElement("div");
    vi.spyOn(surface, "getBoundingClientRect").mockReturnValue(new DOMRect(300, 35, 600, 900));
    const apply = vi.fn();
    const drawer = new ShapeDrawer(
      {
        frameAt: () => ({ slide: 1, left: 300, top: 500, width: 400, height: 250, scale: 1.5 }),
        apply,
      },
      surface,
    );
    const start = new PointerEvent("pointerdown", { clientX: 330, clientY: 545, button: 0 });
    const end = { clientX: 435, clientY: 605 };

    try {
      drawer.arm("rect");
      expect(drawer.startFromPointer(start)).toBe(true);
      document.dispatchEvent(new PointerEvent("pointermove", end));
      expect(drawer.el.style.display).toBe("");
      expect(drawer.el.style.top).toBe("465px");
      expect(drawer.el.querySelector("svg")?.getAttribute("viewBox")).toBe("0 0 70 40");
      document.dispatchEvent(new PointerEvent("pointerup", end));
      expect(apply).toHaveBeenCalledExactlyOnceWith("rect", {
        slide: 1,
        x: 20,
        y: 30,
        w: 70,
        h: 40,
      });
      expect(drawer.el.style.display).toBe("none");

      drawer.arm("rect");
      expect(drawer.startFromPointer(start)).toBe(true);
      document.dispatchEvent(new PointerEvent("pointercancel", end));
      expect(apply).toHaveBeenCalledTimes(1);
    } finally {
      drawer.destroy();
    }
  });
});
