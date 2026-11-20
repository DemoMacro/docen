Object.defineProperty(globalThis, "CanvasRenderingContext2D", {
  configurable: true,
  value: class CanvasRenderingContext2D {},
});

Object.defineProperty(globalThis, "Path2D", {
  configurable: true,
  value: class Path2D {},
});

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
