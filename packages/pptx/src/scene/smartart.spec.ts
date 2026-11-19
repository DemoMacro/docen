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

  it("projects data-model style and color definitions into node fills", () => {
    const options: SmartArtOptions = {
      nodes: [{ text: "A" }],
      style: {
        styleLabels: [
          {
            name: "node0",
            style: {
              lineReference: { index: 1, color: { value: "tx1" } },
              fillReference: { index: 1, color: { value: "accent2" } },
              effectReference: { index: 0, color: { value: "tx1" } },
              fontReference: { collection: "minor", color: { value: "tx1" } },
            },
          },
        ],
      },
      color: {
        styleLabels: [{ name: "node0", fillColorList: { colors: [{ value: "112233" }] } }],
      },
      dataModel: {
        points: [
          { modelId: "doc", type: "doc" },
          {
            modelId: "a",
            type: "node",
            propertySet: { presentationStyleLabel: "node0" },
            text: "A",
          },
        ],
        connections: [{ modelId: "c", sourceId: "doc", destinationId: "a", type: "parOf" }],
      },
    };

    const member = smartArtMember(options, identity, undefined) as Extract<
      LayoutDrawingMember,
      { kind: "smartArt" }
    >;
    expect(member.nodes).toEqual([{ text: "A", children: [], fill: "112233" }]);
  });

  it("projects the cached drawing shapes and resolves their visual attributes", () => {
    const drawing = new TextEncoder().encode(
      '<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
        '<dsp:spTree><dsp:sp><dsp:spPr><a:xfrm><a:off x="9525" y="19050"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="roundRect"/><a:solidFill><a:srgbClr val="123456"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></a:ln></dsp:spPr><dsp:txBody><a:p><a:r><a:rPr sz="1200"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>A</a:t></a:r></a:p></dsp:txBody></dsp:sp></dsp:spTree></dsp:drawing>',
    );
    const member = smartArtMember({ nodes: [], raw: { drawing } }, identity, undefined) as Extract<
      LayoutDrawingMember,
      { kind: "smartArt" }
    >;

    expect(member.drawingShapes).toEqual([
      {
        x: 1,
        y: 2,
        width: 100,
        height: 50,
        text: "A",
        fill: "123456",
        textColor: "FFFFFF",
        lineColor: "ABCDEF",
        lineWidth: 2,
        preset: "roundRect",
        fontSize: 16,
      },
    ]);
  });
});
