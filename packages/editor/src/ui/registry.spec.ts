// @vitest-environment happy-dom

import { expect, it } from "vite-plus/test";

import { registerComponents } from "./registry";

it("waits for the shared UI to register when hosts initialize concurrently", async () => {
  const first = registerComponents();
  const second = registerComponents();

  expect(second).toBe(first);
  await second;
  expect(customElements.get("docen-ribbon-tooltip")).toBeDefined();
  expect(customElements.get("docen-ribbon-tab")).toBeDefined();
});
