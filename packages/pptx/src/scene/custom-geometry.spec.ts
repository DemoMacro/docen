import { describe, expect, it } from "vitest";

import { customGeometryOutlines } from "./custom-geometry";

describe("custom geometry projection", () => {
  it("evaluates adjustment and geometry guide formulas", () => {
    const outlines = customGeometryOutlines(
      {
        adjustmentValues: [{ name: "adjust", formula: "val 25000" }],
        guides: [{ name: "middle", formula: "*/ h adjust 100000" }],
        pathList: [
          {
            commands: [
              { command: "moveTo", point: { x: "l", y: "middle" } },
              { command: "lineTo", point: { x: "r", y: "middle" } },
            ],
          },
        ],
      },
      100,
      40,
    );
    expect(outlines).toHaveLength(1);
    expect(outlines[0]?.d).toBe("M 0.000 10.000 L 100.000 10.000");
  });

  it("projects arcTo as cubic segments using the current cursor", () => {
    const outlines = customGeometryOutlines(
      {
        pathList: [
          {
            commands: [
              { command: "moveTo", point: { x: "r", y: "vc" } },
              {
                command: "arcTo",
                widthRadius: "50",
                heightRadius: "50",
                startAngle: "0",
                sweepAngle: "5400000",
              },
            ],
          },
        ],
      },
      100,
      100,
    );
    expect(outlines).toHaveLength(1);
    expect(outlines[0]?.d).toContain("C");
    expect(outlines[0]?.d.split("C")).toHaveLength(2);
  });
});
