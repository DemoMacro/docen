import type { LayoutDrawingMember } from "@docen/layout";
import type { SmartArtOptions } from "@office-open/pptx";
import { describe, expect, it } from "vitest";

import { smartArtMember } from "./smartart";

const identity = { sx: 1, sy: 1, dx: 0, dy: 0 } as const;

describe("smartArtMember", () => {
  it("prefers complete data-model order over a reversed node projection", () => {
    const doc = "doc";
    const options: SmartArtOptions = {
      nodes: [{ text: "C" }, { text: "B" }, { text: "A" }],
      dataModel: {
        points: [
          { modelId: doc, type: "doc" as const },
          { modelId: "a", type: "node" as const, text: "A" },
          { modelId: "b", type: "node" as const, text: "B" },
          { modelId: "c", type: "node" as const, text: "C" },
        ],
        connections: [
          {
            modelId: "1",
            sourceId: doc,
            destinationId: "a",
            type: "parOf" as const,
          },
          {
            modelId: "2",
            sourceId: doc,
            destinationId: "b",
            type: "parOf" as const,
          },
          {
            modelId: "3",
            sourceId: doc,
            destinationId: "c",
            type: "parOf" as const,
          },
        ],
      },
    };
    const member = smartArtMember(options, identity, undefined) as Extract<
      LayoutDrawingMember,
      { kind: "smartArt" }
    >;
    expect(member.nodes.map((node) => node.text)).toEqual(["A", "B", "C"]);
  });
});
