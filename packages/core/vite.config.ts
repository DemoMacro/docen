import { defineConfig } from "vite-plus";

export default defineConfig({
  pack: {
    entry: ["src/index.ts", "src/geometry/index.ts", "src/paint/index.ts", "src/paint/chart.ts"],
  },
});
