import type { App } from "leafer-ui";

import { indexAtOffset, SHEET_BOUNDS } from "./axis";
import { logicalScrollOffset, physicalScrollOffset } from "./scroll";

const MAX_SCROLL_SIZE = 8_000_000;

async function loadRuntime() {
  const [leafer, painter, { smartArtMember }] = await Promise.all([
    import("leafer-ui"),
    import("@docen/core/paint"),
    import("@docen/pptx"),
  ]);
  return {
    leafer,
    paintChartMember: painter.paintChartMember,
    paintChartExMember: painter.paintChartExMember,
    paintSmartArt: painter.paintSmartArt,
    smartArtMember,
  };
}

type WorksheetRuntime = Awaited<ReturnType<typeof loadRuntime>>;

export interface WorksheetScene {
  readonly app: App;
  readonly runtime: WorksheetRuntime;
  readonly measure: CanvasRenderingContext2D | null;
}

export interface WorksheetMetrics {
  readonly rowHeaderWidth: number;
  readonly headerHeight: number;
  readonly width: number;
  readonly height: number;
  readonly columnX: (column: number) => number;
  readonly columnWidth: (column: number) => number;
  readonly rowY: (row: number) => number;
  readonly rowHeight: (row: number) => number;
  readonly rangeWidth: (startColumn: number, endColumn: number) => number;
  readonly rangeHeight: (startRow: number, endRow: number) => number;
}

interface FrozenPane {
  readonly rows: number;
  readonly columns: number;
}

interface ScrollOrigin {
  readonly row: number;
  readonly column: number;
}

export class WorksheetSurface {
  readonly #window;
  #requested = false;
  #disposed = false;
  #runtime?: WorksheetRuntime;
  #scene?: WorksheetScene;
  #mount?: HTMLElement;
  #frame?: number;
  #resizeObserver?: ResizeObserver;
  #savedScrollLeft = 0;
  #savedScrollTop = 0;

  constructor(
    readonly grid: HTMLElement,
    readonly canvas: HTMLElement,
    readonly view: HTMLElement,
    private readonly redraw: () => void,
    private readonly onError: (error: unknown) => void,
  ) {
    this.#window = view.ownerDocument.defaultView;
    grid.addEventListener("scroll", this.#requestDraw);
    const Observer = this.#window?.ResizeObserver;
    if (Observer) {
      this.#resizeObserver = new Observer(this.#requestDraw);
      this.#resizeObserver.observe(grid);
    }
  }

  #requestDraw = (): void => {
    if (this.#disposed || this.#frame !== undefined) return;
    if (!this.#window?.requestAnimationFrame) {
      this.redraw();
      return;
    }
    this.#frame = this.#window.requestAnimationFrame(() => {
      this.#frame = undefined;
      if (!this.#disposed) this.redraw();
    });
  };

  #layout(width: number, height: number, scale: number): void {
    this.canvas.style.zoom = String(scale);
    this.canvas.style.width = `${Math.min(width, MAX_SCROLL_SIZE / scale)}px`;
    this.canvas.style.height = `${Math.min(height, MAX_SCROLL_SIZE / scale)}px`;
    this.view.style.width = `${this.#physicalSize("x") / scale}px`;
    this.view.style.height = `${this.#physicalSize("y") / scale}px`;
  }

  viewport(metrics: WorksheetMetrics, frozen: FrozenPane, scale: number) {
    return this.#viewport(metrics, frozen, scale);
  }

  layout(metrics: WorksheetMetrics, frozen: FrozenPane, scale: number, origin?: ScrollOrigin) {
    return this.#viewport(metrics, frozen, scale, true, origin);
  }

  scrollOrigin(
    metrics: WorksheetMetrics,
    frozen: FrozenPane,
    scale: number,
  ): ScrollOrigin | undefined {
    if (
      this.grid.scrollLeft === this.#savedScrollLeft &&
      this.grid.scrollTop === this.#savedScrollTop
    )
      return;
    const viewport = this.viewport(metrics, frozen, scale);
    const column = indexAtOffset(
      viewport.frozenX + viewport.contentScrollX,
      metrics.columnX,
      metrics.columnWidth,
      SHEET_BOUNDS.columns,
    );
    const row = indexAtOffset(
      viewport.frozenY + viewport.contentScrollY,
      metrics.rowY,
      metrics.rowHeight,
      SHEET_BOUNDS.rows,
    );
    if (row === undefined || column === undefined) return;
    this.#saveScrollPosition();
    return { row, column };
  }

  #saveScrollPosition(): void {
    this.#savedScrollLeft = this.grid.scrollLeft;
    this.#savedScrollTop = this.grid.scrollTop;
  }

  #viewport(
    metrics: WorksheetMetrics,
    frozen: FrozenPane,
    scale: number,
    layout = false,
    origin?: ScrollOrigin,
  ) {
    const frozenX = metrics.columnX(frozen.columns + 1);
    const frozenY = metrics.rowY(frozen.rows + 1);
    const paneWidth = frozen.columns > 0 ? frozenX : 0;
    const paneHeight = frozen.rows > 0 ? frozenY : 0;
    const extentWidth = metrics.width + paneWidth;
    const extentHeight = metrics.height + paneHeight;
    if (layout) {
      this.#layout(extentWidth, extentHeight, scale);
      if (origin) {
        const x = metrics.columnX(Math.max(frozen.columns + 1, origin.column));
        const y = metrics.rowY(Math.max(frozen.rows + 1, origin.row));
        this.#setScrollOffset(
          "x",
          x - (paneWidth ? 0 : metrics.rowHeaderWidth),
          extentWidth,
          scale,
          true,
        );
        this.#setScrollOffset(
          "y",
          y - (paneHeight ? 0 : metrics.headerHeight),
          extentHeight,
          scale,
          true,
        );
        this.#saveScrollPosition();
      } else {
        if (this.#scrollOffset("x", extentWidth, scale) < paneWidth)
          this.#setScrollOffset("x", paneWidth, extentWidth, scale);
        if (this.#scrollOffset("y", extentHeight, scale) < paneHeight)
          this.#setScrollOffset("y", paneHeight, extentHeight, scale);
      }
    }
    const scrollX = this.#scrollOffset("x", extentWidth, scale);
    const scrollY = this.#scrollOffset("y", extentHeight, scale);
    const contentScrollX = Math.max(0, scrollX - paneWidth);
    const contentScrollY = Math.max(0, scrollY - paneHeight);
    const width = this.#physicalSize("x") / scale;
    const height = this.#physicalSize("y") / scale;
    return {
      scrollX,
      scrollY,
      contentScrollX,
      contentScrollY,
      width,
      height,
      frozenX,
      frozenY,
      columnX: (column: number) =>
        metrics.columnX(column) - (column <= frozen.columns ? 0 : contentScrollX),
      rowY: (row: number) => metrics.rowY(row) - (row <= frozen.rows ? 0 : contentScrollY),
      point: (clientX: number, clientY: number) => {
        const rect = this.grid.getBoundingClientRect();
        const localX = (clientX - rect.left) / scale;
        const localY = (clientY - rect.top) / scale;
        return {
          localX,
          localY,
          x: localX < frozenX ? localX : localX + contentScrollX,
          y: localY < frozenY ? localY : localY + contentScrollY,
        };
      },
      page: (axis: "x" | "y", index: number, direction: -1 | 1): number | undefined => {
        const horizontal = axis === "x";
        const pinned = horizontal ? frozenX : frozenY;
        const pageSize = (horizontal ? width : height) - pinned;
        const pane = horizontal ? paneWidth : paneHeight;
        const scroll = Math.max(pane, horizontal ? scrollX : scrollY);
        const leading = pinned + scroll - pane;
        const end = horizontal ? metrics.width : metrics.height;
        if (pageSize <= 0 || pinned >= end || leading >= end) return undefined;

        const fixed = horizontal ? frozen.columns : frozen.rows;
        if (index <= fixed && direction < 0 && scroll === pane) return undefined;
        const start = horizontal ? metrics.columnX : metrics.rowY;
        const size = horizontal ? metrics.columnWidth : metrics.rowHeight;
        const limit = horizontal ? SHEET_BOUNDS.columns : SHEET_BOUNDS.rows;
        const current = start(index);
        const visible =
          index > fixed && current + size(index) > leading && current < leading + pageSize;
        const origin = visible ? current : leading;
        const distance = visible ? Math.max(pageSize, size(index)) : pageSize;
        const offset = Math.max(pinned, Math.min(end - 0.5, origin + direction * distance));
        const destination = indexAtOffset(offset, start, size, limit);
        if (destination === undefined) return undefined;

        this.#setScrollOffset(
          axis,
          Math.max(pane, scroll + start(destination) - origin),
          horizontal ? extentWidth : extentHeight,
          scale,
        );
        return destination;
      },
      scrollIntoView: (row: number, column: number) => {
        if (row > frozen.rows)
          this.#scrollRangeIntoView(
            "y",
            metrics.rowY(row),
            metrics.rowHeight(row),
            paneHeight,
            metrics.headerHeight,
            extentHeight,
            height,
            scale,
          );
        if (column > frozen.columns)
          this.#scrollRangeIntoView(
            "x",
            metrics.columnX(column),
            metrics.columnWidth(column),
            paneWidth,
            metrics.rowHeaderWidth,
            extentWidth,
            width,
            scale,
          );
      },
    };
  }

  scene(): WorksheetScene | undefined {
    if (this.#disposed) return;
    const runtime = this.#runtime;
    if (!runtime) {
      if (this.#requested || !this.#window?.CanvasRenderingContext2D) return;
      this.#requested = true;
      void loadRuntime()
        .then((loaded) => {
          if (this.#disposed) return;
          this.#runtime = loaded;
          this.redraw();
        })
        .catch((error: unknown) => {
          if (!this.#disposed) this.onError(error);
        });
      return;
    }
    if (!this.#scene) {
      const owner = this.view.ownerDocument;
      const mount = owner.createElement("div");
      mount.style.width = "100%";
      mount.style.height = "100%";
      this.view.append(mount);
      this.#mount = mount;
      this.#scene = {
        runtime,
        app: new runtime.leafer.App({
          view: mount,
          fill: "#ffffff",
          tree: { type: "design" },
          move: { disabled: true },
          wheel: { disabled: true },
        }),
        measure: owner.createElement("canvas").getContext("2d"),
      };
    }
    return this.#scene;
  }

  #scrollOffset(axis: "x" | "y", logicalExtent: number, scale: number): number {
    const physicalSize = this.#physicalSize(axis);
    return logicalScrollOffset(
      axis === "x" ? this.grid.scrollLeft : this.grid.scrollTop,
      Math.min(logicalExtent * scale, MAX_SCROLL_SIZE),
      physicalSize,
      logicalExtent,
      physicalSize / scale,
    );
  }

  #setScrollOffset(
    axis: "x" | "y",
    logicalOffset: number,
    logicalExtent: number,
    scale: number,
    alignToCell = false,
  ): void {
    const physicalSize = this.#physicalSize(axis);
    const offset = physicalScrollOffset(
      logicalOffset,
      Math.min(logicalExtent * scale, MAX_SCROLL_SIZE),
      physicalSize,
      logicalExtent,
      physicalSize / scale,
    );
    const position = alignToCell ? Math.ceil(offset) : offset;
    if (axis === "x") this.grid.scrollLeft = position;
    else this.grid.scrollTop = position;
  }

  #scrollRangeIntoView(
    axis: "x" | "y",
    start: number,
    size: number,
    frozenSize: number,
    headerSize: number,
    extent: number,
    viewport: number,
    scale: number,
  ): void {
    const scroll = Math.max(frozenSize, this.#scrollOffset(axis, extent, scale));
    const headerInset = Math.max(0, headerSize - frozenSize);
    const end = start + size;
    if (start < scroll + headerInset)
      this.#setScrollOffset(axis, Math.max(frozenSize, start - headerInset), extent, scale);
    else if (end > scroll + viewport - frozenSize)
      this.#setScrollOffset(axis, Math.max(frozenSize, end - viewport + frozenSize), extent, scale);
  }

  #physicalSize(axis: "x" | "y"): number {
    return axis === "x" ? this.grid.clientWidth || 800 : this.grid.clientHeight || 600;
  }

  clear(): void {
    this.#scene?.app.destroy();
    this.#scene = undefined;
    this.#mount?.remove();
    this.#mount = undefined;
    this.canvas.style.zoom = "1";
    this.canvas.style.width = "100%";
    this.canvas.style.height = "100%";
  }

  destroy(): void {
    if (this.#disposed) return;
    this.#disposed = true;
    this.grid.removeEventListener("scroll", this.#requestDraw);
    this.#resizeObserver?.disconnect();
    if (this.#frame !== undefined) this.#window?.cancelAnimationFrame?.(this.#frame);
    this.clear();
  }
}
