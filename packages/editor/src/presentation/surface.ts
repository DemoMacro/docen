import { memberAt, type ProjectedPresentation } from "@docen/pptx";
import { App, Group } from "leafer-ui";

import { hitSlide, slideHits } from "./hit-test";
import { paintSlideDeck, repaintSlide, SLIDE_GAP_PX, THUMB_GAP_PX } from "./slide-paint";

export interface SlidePoint {
  slide: number;
  x: number;
  y: number;
}

export interface SlideFrame {
  left: number;
  top: number;
  width: number;
  height: number;
  scale: number;
}

export class SlideSurface {
  #app?: App;
  #mount?: HTMLElement;
  #presentation?: ProjectedPresentation;
  #scale = 1;

  constructor(
    private readonly view: HTMLElement,
    private readonly layout: "slides" | "thumbnails" = "slides",
  ) {}

  render(presentation: ProjectedPresentation, scale: number, slide?: number): void {
    const previous = this.#presentation;
    this.#presentation = presentation;
    this.setScale(scale);
    const app = (this.#app ??= this.#createApp());
    const tree = app.tree;
    if (!tree) return;
    if (tree.scaleX !== scale || tree.scaleY !== scale) tree.scale = { x: scale, y: scale };
    const { pitch, top } = this.#spacing(presentation.heightPx, scale);
    const rerender = (): void => {
      if (this.#app === app) app.forceRender();
    };
    if (
      slide !== undefined &&
      previous?.widthPx === presentation.widthPx &&
      previous.heightPx === presentation.heightPx &&
      tree.children.length === presentation.slides.length
    ) {
      repaintSlide(
        tree,
        presentation,
        slide,
        rerender,
        top + slide * pitch,
        previous.slides[slide],
      );
    } else {
      tree.clear();
      paintSlideDeck(tree, presentation, rerender, pitch, top);
    }
  }

  setScale(scale: number): void {
    const presentation = this.#presentation;
    if (!presentation) return;
    const { pitch, top, gap } = this.#spacing(presentation.heightPx, scale);
    const height = presentation.slides.length * pitch - gap + top * 2;
    this.view.style.width = `${presentation.widthPx * scale}px`;
    this.view.style.height = `${Math.max(0, height * scale)}px`;
    const tree = this.#app?.tree;
    if (tree) {
      if (tree.scaleX !== scale || tree.scaleY !== scale) tree.scale = { x: scale, y: scale };
      if (this.layout === "thumbnails" && this.#scale !== scale)
        for (const [index, slide] of tree.children.entries()) slide.y = index * pitch;
    }
    this.#scale = scale;
  }

  slide(index: number): Group | undefined {
    const node = this.#app?.tree?.children[index];
    if (node instanceof Group) return node;
  }

  frame(index: number): SlideFrame | null {
    const presentation = this.#presentation;
    if (!presentation?.slides[index]) return null;
    const rect = this.view.getBoundingClientRect();
    const scale = rect.width / presentation.widthPx;
    if (!(scale > 0) || !(rect.height > 0)) return null;
    const { pitch, top } = this.#spacing(presentation.heightPx, this.#scale);
    return {
      left: rect.left,
      top: rect.top + (top + index * pitch) * scale,
      width: presentation.widthPx,
      height: presentation.heightPx,
      scale,
    };
  }

  pointAt(clientX: number, clientY: number): SlidePoint | null {
    const first = this.frame(0);
    if (!first) return null;
    const x = (clientX - first.left) / first.scale;
    if (x < 0 || x >= first.width) return null;
    const { pitch } = this.#spacing(first.height, this.#scale);
    const offset = (clientY - first.top) / first.scale;
    const slide = Math.floor(offset / pitch);
    const y = offset - slide * pitch;
    if (!this.#presentation?.slides[slide] || y >= first.height) return null;
    return { slide, x, y };
  }

  hitTest(point: SlidePoint, selectedGroup?: number): number {
    const slide = this.#presentation?.slides[point.slide];
    if (!slide) return -1;
    return hitSlide(slideHits(slide, slide.members), point.x, point.y, (index) => {
      const child = slide.children[index];
      return (
        !child ||
        !("group" in child) ||
        index === selectedGroup ||
        memberAt(child, point.x, point.y) !== null
      );
    });
  }

  destroy(): void {
    const app = this.#app;
    this.#app = undefined;
    this.#presentation = undefined;
    app?.destroy();
    this.#mount?.remove();
    this.#mount = undefined;
    this.view.style.removeProperty("width");
    this.view.style.removeProperty("height");
  }

  #createApp(): App {
    const mount = this.view.ownerDocument.createElement("div");
    mount.style.width = "100%";
    mount.style.height = "100%";
    this.view.append(mount);
    this.#mount = mount;
    return new App({
      view: mount,
      fill: "transparent",
      tree: { type: "design" },
      move: { disabled: true },
      wheel: { disabled: true },
    });
  }

  #spacing(height: number, scale: number): { pitch: number; top: number; gap: number } {
    const thumbnails = this.layout === "thumbnails";
    const gap = thumbnails ? THUMB_GAP_PX / scale : SLIDE_GAP_PX;
    return { pitch: height + gap, top: thumbnails ? 0 : gap, gap };
  }
}
