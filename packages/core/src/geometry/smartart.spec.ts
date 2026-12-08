import { describe, expect, it } from "vitest";

import { projectSmartArt, type SmartArtData } from "./smartart";

const frame = { x: 10, y: 20, width: 400, height: 180 };

describe("projectSmartArt", () => {
  it("builds a reversed equation from ordered operands and sibling transition styles", () => {
    const { drawingShapes } = projectSmartArt(
      {
        layout: "urn:microsoft.com/office/officeart/2005/8/layout/equation1",
        nodes: [],
        dataModel: {
          points: [
            {
              modelId: "document",
              type: "doc",
              propertySet: { presentationLayoutVariables: { direction: { val: "reversed" } } },
            },
            { modelId: "result", text: "Result" },
            { modelId: "left", text: "Left" },
            { modelId: "right", text: "Right" },
            { modelId: "separator", type: "sibTrans" },
            {
              modelId: "separator-style",
              type: "pres",
              propertySet: {
                presentationAssociationId: "separator",
                presentationStyleLabel: "operator",
              },
            },
          ],
          connections: [
            {
              modelId: "first",
              sourceId: "document",
              destinationId: "left",
              sourceOrder: 0,
              siblingTransitionId: "separator",
            },
            { modelId: "second", sourceId: "document", destinationId: "right", sourceOrder: 1 },
            { modelId: "third", sourceId: "document", destinationId: "result", sourceOrder: 2 },
          ],
        },
        color: {
          styleLabels: [
            { name: "node0", textFillColorList: { colors: [{ value: "123456" }] } },
            { name: "operator", fillColorList: { colors: [{ value: "accent2" }] } },
          ],
        },
      },
      frame,
      { accent2: "990000" },
    );
    expect(drawingShapes).toMatchObject([
      { preset: "ellipse", text: "Left", textColor: "123456" },
      { preset: "mathPlus", text: "", fill: "990000" },
      { preset: "ellipse", text: "Right" },
      { preset: "mathEqual", text: "" },
      { preset: "ellipse", text: "Result" },
    ]);
    const [first, plus, last] = [drawingShapes?.[0], drawingShapes?.[1], drawingShapes?.[4]];
    expect(last?.x).toBeCloseTo(0);
    expect((first?.x ?? 0) + (first?.width ?? 0)).toBeCloseTo(frame.width);
    expect(plus?.width).toBeCloseTo((first?.width ?? 0) * 0.58);
    expect((plus?.y ?? 0) + (plus?.height ?? 0) / 2).toBeCloseTo(frame.height / 2);
  });

  it("keeps a single operand centered in a short frame without an operator", () => {
    const { drawingShapes } = projectSmartArt(
      { layout: "equation1", nodes: [{ text: "Single" }] },
      { ...frame, height: 40 },
    );
    expect(drawingShapes).toMatchObject([
      { x: 180, y: 0, width: 40, height: 40, preset: "ellipse", text: "Single" },
    ]);
  });

  it("resolves an equation operand's gradient and shadow through the theme matrix", () => {
    const { drawingShapes } = projectSmartArt(
      {
        layout: "equation1",
        nodes: [],
        dataModel: { points: [{ modelId: "operand", text: "Item" }] },
        style: {
          styleLabels: [
            {
              name: "node0",
              style: {
                lineReference: { index: 0 },
                fillReference: { index: 1 },
                effectReference: { index: 1 },
                fontReference: { collection: "minor", color: { value: "dark1" } },
              },
            },
          ],
        },
      },
      frame,
      { accent1: "234567", accent2: "123456" },
      undefined,
      {
        fillStyles: [
          {
            type: "gradient",
            angle: 90,
            stops: [
              { position: 0, color: { value: "phClr" } },
              { position: 100, color: { value: "accent2", transforms: { alpha: 50 } } },
            ],
          },
        ],
        effectStyles: [
          {
            effects: {
              outerShadow: {
                distance: 19050,
                blurRadius: 9525,
                direction: 90,
                color: { value: "000000", transforms: { alpha: 50 } },
              },
            },
          },
        ],
        lineStyles: [],
        backgroundFillStyles: [],
      },
    );
    expect(drawingShapes?.[0]).toMatchObject({
      fill: {
        type: "linear",
        stops: [
          { offset: 0, color: "#234567" },
          { offset: 1, color: "#12345680" },
        ],
      },
      shadow: { x: 0, y: 2, blur: 1, opacity: 0.5 },
      textColor: "000000",
    });
  });

  it("places a vertical list in rows and retains descendant preset and bullet overrides", () => {
    const list: SmartArtData = {
      layout: "vList5",
      nodes: [],
      dataModel: {
        points: [
          { modelId: "parent", text: "Parent" },
          { modelId: "child", text: "Child" },
          { modelId: "blank", text: "" },
          { modelId: "other", text: "No children" },
          {
            modelId: "detail-style",
            type: "pres",
            propertySet: {
              presentationName: "descendantText",
              presentationAssociationId: "parent",
              presentationStyleLabel: "detail",
              presentationLayoutVariables: { bulletEnabled: { val: false } },
            },
            shapeProperties: { geometry: "heart" },
          },
        ],
        connections: [
          { modelId: "one", sourceId: "parent", destinationId: "child" },
          { modelId: "two", sourceId: "parent", destinationId: "blank" },
        ],
      },
      color: {
        styleLabels: [{ name: "detail", fillColorList: { colors: [{ value: "112233" }] } }],
      },
    };
    const { drawingShapes } = projectSmartArt(list, frame);
    expect(drawingShapes).toMatchObject([
      { preset: "heart", rotation: 90, textRotation: -90, text: "Child", fill: "112233" },
      { preset: "roundRect", x: 0, y: 0, width: 144, text: "Parent" },
      { preset: "roundRect", x: 0, width: 144, text: "No children" },
    ]);
    const rowHeight = frame.height / 2.05;
    expect(drawingShapes?.[0]?.width).toBeCloseTo(rowHeight * 0.8);
    expect(drawingShapes?.[0]?.height).toBeCloseTo(256);
    expect(drawingShapes?.[2]?.y).toBeCloseTo(rowHeight * 1.05);
  });
});
