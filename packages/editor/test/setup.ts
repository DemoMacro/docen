if (typeof globalThis.CanvasRenderingContext2D === "undefined") {
  Object.defineProperty(globalThis, "CanvasRenderingContext2D", {
    configurable: true,
    value: class CanvasRenderingContext2D {},
  });
}

if (typeof globalThis.Path2D === "undefined") {
  Object.defineProperty(globalThis, "Path2D", {
    configurable: true,
    value: class Path2D {},
  });
}

if (typeof window !== "undefined" && typeof OffscreenCanvas !== "undefined") {
  Object.defineProperty(globalThis, "OffscreenCanvas", {
    configurable: true,
    value: undefined,
  });
}

if (typeof HTMLCanvasElement !== "undefined") {
  Object.defineProperty(HTMLCanvasElement.prototype, "getContext", {
    configurable: true,
    value: () => ({
      arc: () => undefined,
      beginPath: () => undefined,
      clearRect: () => undefined,
      closePath: () => undefined,
      drawImage: () => undefined,
      fill: () => undefined,
      fillText: () => undefined,
      lineTo: () => undefined,
      measureText: (text: string) => ({ width: text.length * 7 }),
      moveTo: () => undefined,
      restore: () => undefined,
      rotate: () => undefined,
      save: () => undefined,
      scale: () => undefined,
      setLineDash: () => undefined,
      setTransform: () => undefined,
      stroke: () => undefined,
      strokeText: () => undefined,
      transform: () => undefined,
      translate: () => undefined,
    }),
  });
}
