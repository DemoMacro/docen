Object.defineProperty(globalThis, "CanvasRenderingContext2D", {
  configurable: true,
  value: class CanvasRenderingContext2D {},
});

Object.defineProperty(globalThis, "Path2D", {
  configurable: true,
  value: class Path2D {},
});

if (typeof HTMLCanvasElement !== "undefined")
  Object.defineProperty(HTMLCanvasElement.prototype, "getContext", {
    configurable: true,
    value: () =>
      new Proxy(
        {
          measureText: (text: string) => ({ width: text.length * 7 }),
        },
        {
          get(target, key) {
            return key in target ? target[key as keyof typeof target] : () => undefined;
          },
          set() {
            return true;
          },
        },
      ),
  });

Object.defineProperty(globalThis, "OffscreenCanvas", {
  configurable: true,
  value: class OffscreenCanvas {
    getContext(): object {
      return {
        font: "16px sans-serif",
        fontKerning: "none",
        measureText: (text: string) => ({
          width: text.length * 7,
          fontBoundingBoxAscent: 13.6,
        }),
      };
    }
  },
});
