import type { LayoutDrawingMember } from "@docen/layout";
import type { SmartArtOptions } from "@office-open/pptx";
import { describe, expect, it } from "vitest";

import { smartArtMember } from "./smartart";

const identity = { sx: 1, sy: 1, dx: 0, dy: 0 } as const;

describe("smartArtMember", () => {
  it("lays out uncached converging arrows around the center with legible labels", () => {
    const { drawingShapes } = smartArtMember(
      {
        nodes: [{ text: "First" }, { text: "Second" }, { text: "Third" }],
        layout: "urn:microsoft.com/office/officeart/2005/8/layout/arrow5",
        width: 6096000,
        height: 4064000,
      },
      identity,
      undefined,
      { accent1: "4B7BB5" },
    );
    expect(drawingShapes).toMatchObject([
      { text: "First", preset: "downArrow", rotation: 0, textRotation: 0, fill: "4B7BB5" },
      { text: "Second", preset: "downArrow", rotation: 120, textRotation: -90 },
      { text: "Third", preset: "downArrow", rotation: 240, textRotation: -270 },
    ]);
    const [top, right, left] = drawingShapes!;
    expect(top!.x + top!.width / 2).toBeCloseTo(320);
    expect(right!.x).toBeGreaterThan(top!.x);
    expect(left!.x).toBeLessThan(top!.x);
    expect(right!.y).toBeCloseTo(left!.y);
    expect(right!.y).toBeGreaterThan(top!.y);
  });

  it("projects the associated front inset bevel in pixels and respects point overrides", () => {
    const options: SmartArtOptions = {
      nodes: [],
      style: {
        scene3d: {
          camera: { preset: "orthographicFront" },
          lightRig: { rig: "threePt", direction: "top" },
        },
        styleLabels: [
          {
            name: "inset",
            shape3d: {
              prstMaterial: "plastic",
              bevelT: { prst: "relaxedInset", w: 38100, h: 19050 },
            },
          },
        ],
      },
      dataModel: {
        points: [
          { modelId: "normal", text: "Normal" },
          {
            modelId: "normal-presentation",
            type: "pres",
            propertySet: { presentationAssociationId: "normal", presentationStyleLabel: "inset" },
          },
          {
            modelId: "override",
            text: "Override",
            propertySet: { presentationStyleLabel: "inset" },
            shapeProperties: { shape3d: { extrusionH: 9525 } },
          },
        ],
      },
    };
    const { nodes } = smartArtMember(options, { ...identity, sx: 2, sy: 3 }, undefined);
    expect(nodes.map((node) => node.bevel)).toEqual([{ width: 8, depth: 6 }, undefined]);
  });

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

  it("retains assistant branches and orders siblings by their parent connections", () => {
    const member = smartArtMember(
      {
        nodes: [],
        dataModel: {
          points: [
            { modelId: "root", text: "Manager" },
            { modelId: "second", text: "Second" },
            { modelId: "assistant", type: "asst", text: "Assistant" },
            { modelId: "first", text: "First" },
            { modelId: "report", text: "Assistant report" },
            { modelId: "shadow", type: "pres", text: "Presentation point" },
          ],
          connections: [
            { modelId: "1", sourceId: "root", destinationId: "second", sourceOrder: 2 },
            { modelId: "2", sourceId: "root", destinationId: "assistant", sourceOrder: 0 },
            { modelId: "3", sourceId: "root", destinationId: "first", sourceOrder: 1 },
            { modelId: "4", sourceId: "assistant", destinationId: "report" },
            { modelId: "5", sourceId: "root", destinationId: "shadow", type: "presOf" },
          ],
        },
      },
      identity,
      undefined,
    );

    expect(member.nodes).toMatchObject([
      {
        text: "Manager",
        children: [
          { text: "Assistant", role: "assistant", children: [{ text: "Assistant report" }] },
          { text: "First", children: [] },
          { text: "Second", children: [] },
        ],
      },
    ]);
  });

  it("uses associated presentation styles, theme colors and branch settings", () => {
    const { layout, nodes } = smartArtMember(
      {
        nodes: [],
        layout: {
          uniqueId: "urn:microsoft.com/office/officeart/2005/8/layout/orgChart1#6",
          layoutNode: { name: "organization" },
        },
        color: {
          styleLabels: [
            { name: "node0", fillColorList: { colors: [{ value: "000000" }] } },
            { name: "assistantHighlight", fillColorList: { colors: [{ value: "accent2" }] } },
          ],
        },
        dataModel: {
          points: [
            { modelId: "a", type: "asst", text: "Assistant" },
            {
              modelId: "p1",
              type: "pres",
              propertySet: {
                presentationAssociationId: "a",
                presentationLayoutVariables: { hierBranch: { val: "left" } },
              },
            },
            {
              modelId: "p2",
              type: "pres",
              propertySet: {
                presentationAssociationId: "a",
                presentationStyleLabel: "assistantHighlight",
              },
            },
          ],
        },
      },
      identity,
      undefined,
      { accent2: "123456" },
    );
    expect(layout).toBe("orgChart1");
    expect(nodes).toEqual([
      { text: "Assistant", children: [], role: "assistant", branch: "left", fill: "123456" },
    ]);
  });

  it("preserves text-body paragraph boundaries, inline breaks and shorthand runs", () => {
    const { nodes } = smartArtMember(
      {
        nodes: [],
        dataModel: {
          points: [
            {
              modelId: "one",
              text: "Flattened label",
              textBody: {
                paragraphs: [
                  { children: ["First ", { text: "line" }, { break: true }, "Second line"] },
                  { text: "Third line" },
                ],
              },
            },
          ],
        },
      },
      identity,
      undefined,
    );
    expect(nodes[0]?.text).toBe("First line\nSecond line\nThird line");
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
