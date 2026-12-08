// @vitest-environment happy-dom

import { browserFontMetrics } from "@docen/layout";
import { describe, expect, it, vi } from "vite-plus/test";

import { CanvasStage } from "./surface";

describe("editor surface entry", () => {
  it("observes pages within the supplied scroll container without registering an editor shell", () => {
    const scrollRoot = document.createElement("div");
    const wrapper = document.createElement("div");
    const host = document.createElement("div");
    const overlay = document.createElement("div");
    host.append(overlay);
    wrapper.append(host);
    scrollRoot.append(wrapper);
    document.body.append(scrollRoot);
    const roots: (Element | Document | null | undefined)[] = [];
    const Observer = IntersectionObserver;
    vi.stubGlobal(
      "IntersectionObserver",
      class extends Observer {
        constructor(callback: IntersectionObserverCallback, options?: IntersectionObserverInit) {
          super(callback, options);
          roots.push(options?.root);
        }
      },
    );

    try {
      const stage = new CanvasStage(
        host,
        { metrics: browserFontMetrics, sections: [], sectionOfPage: [] },
        scrollRoot,
      );
      try {
        expect(roots).toEqual([scrollRoot]);
        expect(customElements.get("docen-document")).toBeUndefined();
        expect(customElements.get("docen-workbook")).toBeUndefined();
        expect(customElements.get("docen-presentation")).toBeUndefined();
        expect(customElements.get("fluent-button")).toBeUndefined();
      } finally {
        stage.destroy();
      }
      expect([...host.children]).toEqual([overlay]);
    } finally {
      scrollRoot.remove();
      vi.unstubAllGlobals();
    }
  });
});
