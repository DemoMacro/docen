// @vitest-environment happy-dom
import type { LayoutBlock } from "@docen/layout";
import { flowBoxForPage } from "@docen/layout";
import type {
  DocumentOptions,
  FrameOptions,
  HorizontalPositionOptions,
  ParagraphChild,
  ParagraphStyleOptions,
  RunPropertiesOptions,
  SectionChild,
  SectionPropertiesOptions,
  StylesOptions,
  TableCellOptions,
  TableOptions,
  VerticalPositionOptions,
} from "@office-open/docx";
import { generateDocumentSync, parseDocumentSync } from "@office-open/docx";
import { describe, expect, it } from "vitest";

import { projectDocument, projectFlowBox } from "./document";

// The adapter's contract mirrors the persistence model it consumes:
// per-field cascade (direct pPr → style chain → docDefaults), unit
// conversions (twips/pt/eighths-of-pt/EMU → px), table geometry, placeholder
// boxes for shapes the engine cannot lay out yet.
// Reference values: 1pt = 4/3px, 1tw = 1/15px, 1EMU = 1/9525px, A4 = 11906×16838tw.

// `default` (w:default="1") rides the runtime shape but is not part of the
// public ParagraphStyleOptions type — spell it via intersection.
type DefaultFlaggedStyle = ParagraphStyleOptions & { default?: boolean };

const styles: StylesOptions = {
  paragraphStyles: [
    {
      id: "Normal",
      default: true,
      paragraph: { spacing: { line: 360, lineRule: "auto" } },
      run: { size: 12, font: { ascii: "Times", hAnsi: "Times", eastAsia: "SimSun" } },
    },
    {
      id: "Heading1",
      basedOn: "Normal",
      paragraph: { spacing: { before: 240 }, keepNext: true },
      run: { size: 32, bold: true },
    },
  ] satisfies DefaultFlaggedStyle[],
  characterStyles: [
    // Word's built-in Hyperlink look — what a body link's w:rStyle resolves.
    { id: "Hyperlink", name: "Hyperlink", run: { color: "0563C1", underline: { type: "single" } } },
  ],
  default: {
    document: {
      paragraph: { spacing: { after: 160 }, indent: { firstLineChars: 200 } },
      run: { size: 10.5 },
    },
  },
};

const doc = (
  children: SectionChild[],
  sectionProps?: SectionPropertiesOptions,
): DocumentOptions => ({
  styles,
  sections: [{ children, ...(sectionProps ? { properties: sectionProps } : {}) }],
});

/** Single-section documents: the first (only) projected section. */
const oneSection = (doc: DocumentOptions) => projectDocument(doc).sections[0]!;

describe("projectDocument style cascade", () => {
  it("projects plain-text altChunks as normal flow paragraphs", () => {
    const { blocks } = oneSection(
      doc([
        {
          altChunk: {
            data: new TextEncoder().encode("first\r\nsecond"),
            contentType: "text/plain",
            extension: "txt",
          },
        },
      ]),
    );

    expect(blocks).toHaveLength(2);
    expect(blocks.every((block) => block.kind === "paragraph")).toBe(true);
    expect(
      blocks
        .filter((block) => block.kind === "paragraph")
        .map((block) =>
          block.inline
            .filter((item) => item.kind === "text")
            .map((item) => item.text)
            .join(""),
        ),
    ).toEqual(["first", "second"]);
  });

  it("projects HTML altChunks as flow paragraphs with block breaks", () => {
    const { blocks } = oneSection(
      doc([
        {
          altChunk: {
            data: "<h1>Title</h1><p>Hello <strong>Ada</strong><br>world &amp; team</p><ul><li>One</li><li>Two</li></ul>",
            contentType: "text/html",
            extension: "html",
          },
        },
      ]),
    );

    expect(
      blocks
        .filter((block) => block.kind === "paragraph")
        .map((block) =>
          block.inline
            .filter((item) => item.kind === "text")
            .map((item) => item.text)
            .join(""),
        ),
    ).toEqual(["Title", "Hello Ada", "world & team", "• One", "• Two"]);
  });

  it("projects embedded DOCX altChunks through the normal document layout", () => {
    const embedded = new Uint8Array(
      generateDocumentSync(
        doc([{ paragraph: { children: [{ text: "Embedded", bold: true }] } }]),
      ) as Buffer,
    );
    const { blocks } = oneSection(
      doc([
        { paragraph: "Before" },
        {
          altChunk: {
            data: embedded,
            contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            extension: "docx",
          },
        },
        { paragraph: "After" },
      ]),
    );

    expect(blocks.map((block) => block.kind)).toEqual(["paragraph", "paragraph", "paragraph"]);
    const embeddedParagraph = blocks[1];
    if (embeddedParagraph?.kind !== "paragraph") throw new Error("expected embedded paragraph");
    expect(embeddedParagraph.inline).toContainEqual(
      expect.objectContaining({
        kind: "text",
        text: "Embedded",
        style: expect.objectContaining({ bold: true }),
      }),
    );
  });

  it("keeps malformed embedded DOCX altChunks visible as placeholders", () => {
    const { blocks } = oneSection(
      doc([
        {
          altChunk: {
            data: new Uint8Array([1, 2, 3]),
            contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            extension: "docx",
          },
        },
      ]),
    );

    expect(blocks).toEqual([{ kind: "placeholder", heightPx: 48, label: "altChunk" }]);
  });

  it("projects transparent inline containers as their visible runs", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                smartTag: {
                  element: "PlaceType",
                  uri: "urn:schemas-microsoft-com:office:smarttags",
                  children: [{ text: "Smart" }],
                },
              },
              {
                customXml: {
                  element: "PlaceName",
                  children: [{ text: " Custom" }],
                },
              },
              { dir: { val: "ltr", children: [{ text: " Dir" }] } },
              { bdo: { val: "ltr", children: [{ text: " Bdo" }] } },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    expect(para?.kind).toBe("paragraph");
    if (para?.kind !== "paragraph") return;
    const text = para.inline
      .filter((item) => item.kind === "text")
      .map((item) => (item.kind === "text" ? item.text : ""))
      .join("");
    expect(text).toBe("Smart Custom Dir Bdo");
  });

  it("resolves core-property data bindings in content controls", () => {
    const { blocks } = oneSection({
      ...doc([
        {
          sdt: {
            properties: {
              dataBinding: {
                xpath: "/ns1:coreProperties[1]/ns0:description[1]",
                storeItemID: "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}",
              },
              text: { multiLine: true },
            },
            children: [{ paragraph: "placeholder" }],
          },
        },
      ]),
      description: "bound first\n\nbound third",
    });
    expect(
      blocks.flatMap((block) =>
        block.kind === "paragraph"
          ? [
              block.inline
                .filter((item) => item.kind === "text")
                .map((item) => (item.kind === "text" ? item.text : ""))
                .join(""),
            ]
          : [],
      ),
    ).toEqual(["bound first", "", "bound third"]);
  });

  it("resolves spacing/indent per field through the whole cascade", () => {
    const { blocks } = oneSection(doc([{ paragraph: { children: ["hi"] } }]));
    const para = blocks[0];
    expect(para?.kind).toBe("paragraph");
    if (para?.kind !== "paragraph") return;
    // line=360 auto from Normal (style chain); after=160 from docDefaults;
    // before unset → 0; firstLineChars=200 → 2em × Normal's 12pt.
    expect(para.spacing!.lineHeight).toEqual({ rule: "multiple", factor: 1.5 });
    expect(para.spacing!.afterPx).toBeCloseTo(160 / 15, 5);
    expect(para.spacing!.beforePx).toBe(0);
    expect(para.indent?.firstLinePx).toBeCloseTo(2 * 12 * (4 / 3), 5);
    // Default run: the style chain's Normal run (12pt, slot fonts).
    expect(para.defaultTextStyle?.sizePx).toBeCloseTo(12 * (4 / 3), 5);
    expect(para.defaultTextStyle?.family).toEqual({ latin: "Times", eastAsia: "SimSun" });
  });

  it("enables kerning only when the effective run size reaches the threshold", () => {
    const paragraph = (run: Partial<RunPropertiesOptions>) =>
      oneSection({
        styles: {
          default: { document: { run: { size: 12, kern: 12 } } },
        },
        sections: [{ children: [{ paragraph: { children: [{ text: "AV", ...run }] } }] }],
      }).blocks[0];

    const defaultRun = paragraph({});
    const thresholdHit = paragraph({ size: 12 });
    const belowThreshold = paragraph({ size: 11 });
    const explicitlyDisabled = paragraph({ size: 12, kern: 0 });

    expect(defaultRun?.kind === "paragraph" ? defaultRun.inline[0] : undefined).toMatchObject({
      style: { kerning: true },
    });
    expect(thresholdHit?.kind === "paragraph" ? thresholdHit.inline[0] : undefined).toMatchObject({
      style: { kerning: true },
    });
    expect(
      belowThreshold?.kind === "paragraph" ? belowThreshold.inline[0] : undefined,
    ).toMatchObject({ style: { kerning: false } });
    expect(
      explicitlyDisabled?.kind === "paragraph" ? explicitlyDisabled.inline[0] : undefined,
    ).toMatchObject({ style: { kerning: false } });
  });

  it("keeps kerning disabled when no source threshold is declared", () => {
    const { blocks } = oneSection({
      sections: [{ children: [{ paragraph: { children: [{ text: "AV", size: 24 }] } }] }],
    });
    const text = blocks[0]?.kind === "paragraph" ? blocks[0].inline[0] : undefined;
    expect(text?.kind === "text" ? text.style.kerning : undefined).toBeUndefined();
  });

  it("cascades every run field from the style chain to bare runs", () => {
    const withColor: StylesOptions = {
      ...styles,
      paragraphStyles: [
        ...styles.paragraphStyles!,
        {
          id: "Toc3",
          basedOn: "Normal",
          run: { bold: true, color: "C00000" },
        } as NonNullable<typeof styles.paragraphStyles>[number],
      ],
    };
    const { blocks } = oneSection({
      styles: withColor,
      sections: [
        {
          children: [
            { paragraph: { style: "Toc3", children: ["entry"] } },
            { paragraph: { style: "Toc3", children: [{ text: "off", bold: false }] } },
          ],
        },
      ],
    });
    const bare = blocks[0];
    expect(bare?.kind).toBe("paragraph");
    if (bare?.kind === "paragraph") {
      const text = bare.inline.find((i) => i.kind === "text");
      // A run with no rPr of its own inherits the style's bold AND color.
      expect(text && text.kind === "text" ? text.style.bold : undefined).toBe(true);
      expect(text && text.kind === "text" ? text.style.color : undefined).toBe("C00000");
    }
    const off = blocks[1];
    expect(off?.kind).toBe("paragraph");
    if (off?.kind === "paragraph") {
      const text = off.inline.find((i) => i.kind === "text");
      // A direct w:b val=0 on the run still beats the style chain.
      expect(text && text.kind === "text" ? text.style.bold : undefined).toBe(false);
    }
  });

  it("applies a parent run's style to nested 0.15 text payloads", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                bold: true,
                size: 28,
                children: [{ text: "Nested", preserveSpace: true }],
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    expect(para?.kind).toBe("paragraph");
    if (para?.kind !== "paragraph") return;
    const text = para.inline.find((item) => item.kind === "text");
    expect(text && text.kind === "text" ? text.style.bold : undefined).toBe(true);
    expect(text && text.kind === "text" ? text.style.sizePx : undefined).toBeCloseTo(
      28 * (4 / 3),
      5,
    );
  });

  it("converts a 0.15 point-valued default tab stop to pixels", () => {
    const { blocks } = oneSection({
      settings: { defaultTabStop: "36pt" },
      sections: [{ children: [{ paragraph: { text: "hi" } }] }],
    });
    expect(blocks[0]).toMatchObject({ defaultTabStopPx: 48 });
  });

  it("inherits tab stops through the header paragraph style chain", () => {
    const { furniture } = oneSection({
      styles: {
        ...styles,
        paragraphStyles: [
          ...(styles.paragraphStyles ?? []),
          {
            id: "HeaderandFooter",
            name: "Header and Footer",
            paragraph: {
              tabStops: [
                { position: 709, type: "clear" },
                { position: 4819, type: "center" },
                { position: 9638, type: "right" },
              ],
            },
          },
          { id: "Header", name: "Header", basedOn: "HeaderandFooter" },
        ],
      },
      settings: { defaultTabStop: 709 },
      sections: [
        {
          headers: {
            default: [
              {
                paragraph: {
                  style: "Header",
                  children: [{ children: [{ tab: true }] }, { text: "right" }],
                },
              },
            ],
          },
          children: [],
        },
      ],
    });
    expect(furniture.header?.[0]).toMatchObject({
      kind: "paragraph",
      tabStops: [
        { positionPx: expect.closeTo(709 / 15), type: "left" },
        { positionPx: expect.closeTo(4819 / 15), type: "center" },
        { positionPx: expect.closeTo(9638 / 15), type: "right" },
      ],
      defaultTabStopPx: expect.closeTo(709 / 15),
    });
  });

  it("resolves 0.15 theme tokens from the parsed theme", () => {
    const themedStyles: StylesOptions = {
      ...styles,
      characterStyles: [
        ...styles.characterStyles!,
        {
          id: "Themed",
          name: "Themed",
          run: { font: { asciiTheme: "majorHAnsi", eastAsiaTheme: "majorEastAsia" } },
        },
      ],
    };
    const { blocks } = oneSection({
      theme: {
        fontScheme: {
          majorFont: {
            latin: { typeface: "Custom Serif" },
            eastAsian: { typeface: "Custom Han" },
          },
          minorFont: { latin: { typeface: "Custom Sans" } },
        },
      },
      styles: themedStyles,
      sections: [
        {
          children: [{ paragraph: { children: [{ style: "Themed", text: "hi" }] } }],
        },
      ],
    });
    const para = blocks[0];
    expect(para?.kind).toBe("paragraph");
    if (para?.kind !== "paragraph") return;
    const text = para.inline.find((item) => item.kind === "text");
    expect(text && text.kind === "text" ? text.style.family : undefined).toEqual({
      latin: "Custom Serif",
      eastAsia: "Custom Han",
    });
  });

  it("keeps the chain font when a run carries an empty font shell", () => {
    // A round-tripped run can carry an rFonts object with no usable slot;
    // that shell must not shadow the style chain's face (it used to resolve
    // to empty slots and the painter fell to its fallback font).
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [{ text: "x", font: {} as unknown as never }],
          },
        },
      ]),
    );
    const para = blocks[0];
    expect(para?.kind).toBe("paragraph");
    if (para?.kind !== "paragraph") return;
    const text = para.inline.find((i) => i.kind === "text");
    expect(text && text.kind === "text" ? text.style.family : undefined).toEqual({
      latin: "Times",
      eastAsia: "SimSun",
    });
  });

  it("inherits one rFonts slot while keeping the other run's explicit slot", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [{ text: "x", font: { eastAsia: "Custom Han" } }],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const text = para.inline.find((item) => item.kind === "text");
    expect(text && text.kind === "text" ? text.style.family : undefined).toEqual({
      latin: "Times",
      eastAsia: "Custom Han",
    });
  });

  it("selects theme CJK faces with the document's eastAsia language", () => {
    const themedStyles: StylesOptions = {
      ...styles,
      characterStyles: [
        ...styles.characterStyles!,
        {
          id: "JapaneseTheme",
          name: "JapaneseTheme",
          run: { font: { eastAsiaTheme: "majorEastAsia" } },
        },
      ],
    };
    const { blocks } = oneSection({
      settings: { themeFontLang: { eastAsia: "ja-JP" } },
      theme: {
        fontScheme: {
          majorFont: {
            latin: { typeface: "Custom Serif" },
            supplementalFonts: [{ script: "Jpan", typeface: "Custom Jpan" }],
          },
          minorFont: { latin: { typeface: "Custom Sans" } },
        },
      },
      styles: themedStyles,
      sections: [
        {
          children: [{ paragraph: { children: [{ style: "JapaneseTheme", text: "hi" }] } }],
        },
      ],
    });
    const para = blocks[0];
    expect(para?.kind).toBe("paragraph");
    if (para?.kind !== "paragraph") return;
    const text = para.inline.find((item) => item.kind === "text");
    expect(text && text.kind === "text" ? text.style.family : undefined).toEqual({
      latin: "Times",
      eastAsia: "Custom Jpan",
    });
  });

  it("resolves theme colors with Word tint and shade transforms", () => {
    const { blocks } = oneSection({
      ...doc([
        {
          paragraph: {
            children: [
              {
                text: "theme",
                color: { themeColor: "accent1" },
                underline: { type: "single", themeColor: "accent1", themeShade: "40" },
              },
            ],
            shading: { type: "clear", themeFill: "accent1", themeTint: "80" },
            border: {
              bottom: { style: "single", size: 4, themeColor: "accent1", themeShade: "40" },
            },
          },
        },
      ]),
      theme: { colorScheme: { accent1: "4472C4" } },
    });
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline[0]).toMatchObject({
      kind: "text",
      style: { color: "4472C4", underlineColor: "111D31" },
    });
    expect(para.shadingFill).toBe("A2B9E2");
    expect(para.borders?.bottom).toMatchObject({ color: "111D31" });
  });

  it("resolves the page background's theme color", () => {
    const { background } = projectDocument({
      ...doc([]),
      theme: { colorScheme: { accent1: "4472C4" } },
      background: { themeColor: "accent1" },
    });

    expect(background).toMatchObject({ color: "4472C4" });
  });

  it("resolves chart DrawingML theme colors before rendering", () => {
    const { blocks } = oneSection({
      ...doc([
        {
          paragraph: {
            children: [
              {
                chart: {
                  type: "column",
                  categories: ["Q1"],
                  series: [
                    {
                      name: "Sales",
                      values: [1],
                      shapeProperties: {
                        fill: {
                          type: "solid",
                          color: { value: "accent1", transforms: { lumMod: 50 } },
                        },
                      },
                    },
                  ],
                  transformation: { width: 914400, height: 914400 },
                },
              },
            ],
          },
        },
      ]),
      theme: { colorScheme: { accent1: "4472C4" } },
    });
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    const picture = paragraph.inline.find((item) => item.kind === "picture");
    if (picture?.kind !== "picture") throw new Error("expected inline chart picture");
    const member = picture.members?.find((item) => item.kind === "chart");
    if (member?.kind !== "chart") throw new Error("expected chart member");
    const series = (
      member.chart as { series?: Array<{ shapeProperties?: { fill?: { color?: unknown } } }> }
    ).series?.[0];
    expect(series?.shapeProperties?.fill?.color).toBe("203864");
  });

  it("projects inline canvas and SmartArt through drawing members", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wordprocessingCanvas: {
                  children: [
                    {
                      type: "png",
                      fileName: "canvas.png",
                      data: new Uint8Array([121, 88]),
                      transformation: {
                        offset: { x: 0, y: 0 },
                        width: 914400,
                        height: 457200,
                      },
                    },
                  ],
                  transformation: { width: 914400, height: 457200 },
                },
              },
              {
                smartArt: {
                  nodes: [{ text: "Root", children: [{ text: "Child" }] }],
                  layout: "hierarchy1",
                  transformation: { width: 914400, height: 457200 },
                },
              },
            ],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    const pictures = paragraph.inline.filter((item) => item.kind === "picture");
    expect(pictures).toHaveLength(2);
    const canvas = pictures[0];
    const smartArt = pictures[1];
    if (canvas?.kind !== "picture" || smartArt?.kind !== "picture") {
      throw new Error("expected inline drawing pictures");
    }
    expect(canvas.members).toMatchObject([{ kind: "picture", src: "data:image/png;base64,eVg=" }]);
    expect(smartArt.members).toMatchObject([
      {
        kind: "smartArt",
        layout: "hierarchy1",
        nodes: [{ text: "Root", children: [{ text: "Child" }] }],
      },
    ]);
  });

  it("projects Word SmartArt from its data model and cached drawing", () => {
    const drawing = new TextEncoder().encode(`
      <diagram:drawing xmlns:diagram="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <diagram:spTree><diagram:sp>
          <diagram:spPr><a:xfrm rot="5400000"><a:off x="19050" y="28575"/><a:ext cx="381000" cy="190500"/></a:xfrm>
            <a:prstGeom prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="val 25000"/></a:avLst></a:prstGeom>
            <a:solidFill><a:srgbClr val="FF0000"><a:tint val="40000"/><a:alpha val="50000"/></a:srgbClr></a:solidFill>
            <a:ln><a:noFill/></a:ln>
          </diagram:spPr>
          <diagram:style><a:fontRef idx="minor"><a:srgbClr val="123456"/></a:fontRef></diagram:style>
          <diagram:txBody><a:p><a:r><a:t>First</a:t></a:r><a:br/><a:r><a:t>Second</a:t></a:r></a:p>
            <a:p><a:r><a:t>Third</a:t></a:r></a:p>
          </diagram:txBody>
        </diagram:sp></diagram:spTree>
      </diagram:drawing>`);
    const diagram = {
      nodes: [],
      layout: "urn:example/layout/hierarchy1#1",
      transformation: { width: 914400, height: 457200 },
      dataModel: {
        points: [
          { modelId: "parent", text: "Parent" },
          { modelId: "child", text: "Child" },
        ],
        connections: [{ modelId: "edge", sourceId: "parent", destinationId: "child" }],
      },
    };
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [{ smartArt: diagram }, { smartArt: { ...diagram, raw: { drawing } } }],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    const pictures = paragraph.inline.filter((item) => item.kind === "picture");
    expect(pictures[0]?.members).toMatchObject([
      {
        kind: "smartArt",
        layout: "hierarchy1",
        width: 96,
        height: 48,
        nodes: [{ text: "Parent", children: [{ text: "Child" }] }],
      },
    ]);
    expect(pictures[1]?.members).toMatchObject([
      {
        kind: "smartArt",
        drawingShapes: [
          {
            x: 2,
            y: 3,
            width: 40,
            height: 20,
            rotation: 90,
            preset: "rightArrow",
            adjustmentValues: [{ name: "adj1", formula: "val 25000" }],
            fill: "FFCBCB80",
            lineColor: null,
            text: "First\nSecond\nThird",
            textColor: "123456",
          },
        ],
      },
    ]);
  });

  it("lays out uncached radial SmartArt from its nested points and indexed colors", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                smartArt: {
                  nodes: [],
                  layout: "radial5",
                  transformation: { width: 1905000, height: 1905000 },
                  color: {
                    styleLabels: [
                      {
                        name: "satellite",
                        fillColorList: {
                          meth: "span",
                          hueDir: "counterClockwise",
                          colors: [{ value: "FF0000" }, { value: "00FF00" }],
                        },
                      },
                    ],
                  },
                  dataModel: {
                    points: [
                      { modelId: "center", text: "" },
                      ...["North", "East", "West"].flatMap((text, index) => [
                        { modelId: text, text },
                        {
                          modelId: `${text}-pres`,
                          type: "pres" as const,
                          propertySet: {
                            presentationAssociationId: text,
                            presentationStyleLabel: "satellite",
                            presentationStyleIndex: index,
                            presentationStyleCount: 3,
                          },
                        },
                      ]),
                    ],
                    connections: ["North", "East", "West"].map((destinationId, sourceOrder) => ({
                      modelId: `edge-${sourceOrder}`,
                      sourceId: "center",
                      destinationId,
                      sourceOrder,
                    })),
                  },
                },
              },
            ],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    const picture = paragraph.inline.find((item) => item.kind === "picture");
    const diagram = picture?.members?.find((item) => item.kind === "smartArt");
    const shapes = diagram?.drawingShapes ?? [];
    expect(shapes.slice(0, 3).map(({ preset, rotation }) => ({ preset, rotation }))).toEqual([
      { preset: "rightArrow", rotation: -90 },
      { preset: "rightArrow", rotation: 30 },
      { preset: "rightArrow", rotation: 150 },
    ]);
    expect(shapes.slice(3).map(({ preset, text, fill }) => ({ preset, text, fill }))).toEqual([
      { preset: "ellipse", text: "", fill: "FF0000" },
      { preset: "ellipse", text: "North", fill: "FF0000" },
      { preset: "ellipse", text: "East", fill: "FFFF00" },
      { preset: "ellipse", text: "West", fill: "00FF00" },
    ]);
    const [center, north, east, west] = shapes.slice(3);
    expect(north!.x + north!.width / 2).toBeCloseTo(center!.x + center!.width / 2);
    expect(north!.y + north!.height).toBeLessThan(center!.y);
    expect(west!.x + west!.width).toBeLessThan(east!.x);
  });

  it("projects canvas background and whole formatting around its children", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wordprocessingCanvas: {
                  children: [
                    {
                      type: "png",
                      fileName: "canvas.png",
                      data: new Uint8Array([121, 88]),
                      transformation: {
                        offset: { x: 0, y: 0 },
                        width: 914400,
                        height: 457200,
                      },
                    },
                  ],
                  transformation: { width: 914400, height: 457200 },
                  background: {
                    fill: { type: "solid", color: "112233" },
                    effects: {
                      outerShadow: {
                        distance: 914400,
                        direction: 0,
                        blurRadius: 914400,
                        color: { value: "000000" },
                      },
                    },
                  },
                  whole: {
                    outline: { type: "solidFill", color: { value: "ABCDEF" }, width: 12700 },
                    effects: {
                      outerShadow: {
                        distance: 914400,
                        direction: 90,
                        blurRadius: 0,
                        color: { value: "334455" },
                      },
                    },
                  },
                },
              },
            ],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    const canvas = paragraph.inline[0];
    if (canvas?.kind !== "picture") throw new Error("expected canvas picture");
    expect(canvas.members).toMatchObject([
      {
        kind: "shape",
        fill: "112233",
        shadow: { x: 96, y: 0, blur: 96, color: "000000" },
      },
      { kind: "picture", src: "data:image/png;base64,eVg=" },
      {
        kind: "shape",
        line: { color: "ABCDEF", px: 1.3333333333333333 },
        shadow: { x: 0, y: 96, color: "334455" },
      },
    ]);
  });

  it("uses a canvas VML fallback when its modern children are absent", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wordprocessingCanvas: {
                  children: [],
                  transformation: { width: 914400, height: 457200 },
                  vmlFallback:
                    '<mc:Fallback><w:pict><v:rect style="position:absolute;left:0pt;top:0pt;width:24pt;height:12pt" fillcolor="#FF0000" strokecolor="#000000"/></w:pict></mc:Fallback>',
                },
              },
            ],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    const canvas = paragraph.inline[0];
    if (canvas?.kind !== "picture") throw new Error("expected canvas picture");
    expect(canvas.members).toMatchObject([
      {
        kind: "shape",
        preset: "rect",
        width: 32,
        height: 16,
        fill: "FF0000",
        line: { color: "000000" },
      },
    ]);
  });

  it("anchors floating canvas and SmartArt without leaking them into inline flow", () => {
    const floating = {
      horizontalPosition: { relative: "column", offset: 0 } satisfies HorizontalPositionOptions,
      verticalPosition: { relative: "paragraph", offset: 0 } satisfies VerticalPositionOptions,
    };
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wordprocessingCanvas: {
                  children: [],
                  transformation: { width: 914400, height: 457200 },
                  floating,
                },
              },
              {
                smartArt: {
                  nodes: [{ text: "A" }],
                  transformation: { width: 914400, height: 457200 },
                  floating,
                },
              },
            ],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(paragraph.inline).toHaveLength(0);
    expect(paragraph.drawings).toHaveLength(2);
    expect(paragraph.drawings?.[0]?.members).toEqual([]);
    expect(paragraph.drawings?.[1]?.members).toMatchObject([
      { kind: "smartArt", nodes: [{ text: "A" }] },
    ]);
  });

  it("projects common inline VML shapes through picture members", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                pict: {
                  children: [
                    {
                      rect: {
                        style: { width: "30pt", height: "12pt" },
                        filled: true,
                        fillcolor: "#123456",
                        stroked: true,
                        strokecolor: "#ABCDEF",
                        strokeweight: "1pt",
                      },
                    },
                  ],
                },
              },
            ],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(paragraph.drawings ?? []).toHaveLength(0);
    expect(paragraph.inline).toMatchObject([
      {
        kind: "picture",
        members: [
          {
            kind: "shape",
            preset: "rect",
            fill: "123456",
            line: { color: "ABCDEF" },
          },
        ],
      },
    ]);
  });

  it("projects VML polyline, curve, and arc as scaled paths with shape effects", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                pict: {
                  children: [
                    {
                      polyline: {
                        coordsize: "100,50",
                        points: "0,0 100,50 0,50",
                        filled: false,
                        strokecolor: "#123456",
                        style: {
                          left: "0pt",
                          top: "0pt",
                          width: "30pt",
                          height: "15pt",
                          rotation: 30,
                        },
                        shadow: { on: true, color: "#000000", opacity: "0.5", offset: "2pt,3pt" },
                      },
                    },
                    {
                      curve: {
                        coordsize: "100,100",
                        from: "0,0",
                        control1: "0,100",
                        control2: "100,0",
                        to: "100,100",
                        style: { left: "32pt", top: "0pt", width: "30pt", height: "30pt" },
                      },
                    },
                    {
                      arc: {
                        startAngle: 0,
                        endAngle: 90,
                        style: { left: "64pt", top: "0pt", width: "30pt", height: "30pt" },
                      },
                    },
                  ],
                },
              },
            ],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    const picture = paragraph.inline.find((item) => item.kind === "picture");
    if (picture?.kind !== "picture") throw new Error("expected VML drawing picture");
    expect(picture.members).toMatchObject([
      {
        kind: "path",
        d: "M 0 0 L 40 20 L 0 20",
        rotation: 30,
        line: { color: "123456" },
        shadow: { x: 2.6666666666666665, y: 4, color: "000000", opacity: 0.5 },
      },
      { kind: "path", d: "M 0 0 C 0 40 40 0 40 40" },
      { kind: "path", d: expect.stringMatching(/^M 40 20 C /) },
    ]);
  });

  it("projects inline and floating ChartEx without coercing it into ChartSpace", () => {
    const floating = {
      horizontalPosition: { relative: "column", offset: 0 } satisfies HorizontalPositionOptions,
      verticalPosition: { relative: "paragraph", offset: 0 } satisfies VerticalPositionOptions,
    };
    const chartEx = { transformation: { width: 914400, height: 457200 } } satisfies Extract<
      ParagraphChild,
      { chartEx: unknown }
    >["chartEx"];
    const inlineChartEx = { chartEx } satisfies Extract<ParagraphChild, { chartEx: unknown }>;
    const floatingChartEx = {
      chartEx: { ...chartEx, floating },
    } satisfies Extract<ParagraphChild, { chartEx: unknown }>;
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [inlineChartEx, floatingChartEx],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    const inline = paragraph.inline.find((item) => item.kind === "picture");
    if (inline?.kind !== "picture") throw new Error("expected inline ChartEx");
    expect(inline.members).toMatchObject([{ kind: "chartEx", chartEx }]);
    expect(paragraph.drawings).toMatchObject([{ members: [{ kind: "chartEx", chartEx }] }]);
  });

  it("direct attrs win and basedOn ancestors fill gaps (Heading1 → Normal)", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            heading: "Heading1",
            spacing: { before: 480 },
            children: ["H"],
          },
        },
      ]),
    );
    const h = blocks[0];
    if (h?.kind !== "paragraph") throw new Error("expected paragraph");
    // Direct before=480 wins over Heading1's 240; line=360 comes through the
    // basedOn chain from Normal; keepNext comes from the style chain.
    expect(h.spacing!.beforePx).toBeCloseTo(480 / 15, 5);
    expect(h.spacing!.lineHeight).toEqual({ rule: "multiple", factor: 1.5 });
    expect(h.defaultTextStyle?.sizePx).toBeCloseTo(32 * (4 / 3), 5);
    expect(h.defaultTextStyle?.bold).toBe(true);
    expect(h.keepNext).toBe(true);
    expect(h.widowControl).toBe(true);
  });

  it("resolves run rPr over the defaults and converts breaks/pictures", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                text: "abc",
                size: 24,
                bold: true,
                characterSpacing: 20,
              },
              { text: "def" },
              { break: 1 },
              {
                children: [
                  {
                    picture: {
                      type: "png",
                      data: "x",
                      transformation: { width: 609600, height: 457200 },
                    },
                  },
                ],
              },
              {
                picture: {
                  type: "png",
                  data: "eA",
                  transformation: { width: 609600, height: 457200 },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline).toHaveLength(5);
    const [marked, plain, br, pic, topLevelPic] = para.inline;
    if (marked.kind === "text") {
      expect(marked.style.sizePx).toBeCloseTo(24 * (4 / 3), 5);
      expect(marked.style.bold).toBe(true);
      expect(marked.style.letterSpacingPx).toBeCloseTo(20 / 15, 5);
    } else throw new Error("expected text");
    if (plain.kind === "text") {
      // An unstyled run falls back to the paragraph default (Normal 12pt).
      expect(plain.style.sizePx).toBeCloseTo(12 * (4 / 3), 5);
      expect(plain.style.bold).toBeUndefined();
    }
    expect(br).toEqual({ kind: "break" });
    // 609600×457200 EMU = 64×48 px at 96 dpi — nested and paragraph-child slot.
    expect(pic).toEqual({
      kind: "picture",
      widthPx: 64,
      heightPx: 48,
      src: "data:image/png;base64,x",
    });
    expect(topLevelPic).toEqual({
      kind: "picture",
      widthPx: 64,
      heightPx: 48,
      src: "data:image/png;base64,eA",
    });
  });

  it("projects a picture's transformation rotation", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                picture: {
                  type: "png",
                  data: "x",
                  transformation: { width: 609600, height: 457200, rotation: 45 },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline[0]).toEqual({
      kind: "picture",
      widthPx: 64,
      heightPx: 48,
      src: "data:image/png;base64,x",
      rotation: 45,
    });
  });

  it("projects an absolute legacy VML group without leaking its text into flow", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                pict: {
                  children: [
                    {
                      group: {
                        coordorigin: "100,200",
                        coordsize: "400,800",
                        style: {
                          marginLeft: "12pt",
                          marginTop: "15pt",
                          width: "60pt",
                          height: "80pt",
                        },
                        children: [
                          {
                            shape: {
                              style: { left: 100, top: 200, width: 200, height: 400 },
                              textbox: {
                                txbxContent:
                                  "<w:p><w:r><w:t>first</w:t></w:r></w:p>" +
                                  "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>second</w:t></w:r></w:p>",
                              },
                            },
                          },
                          {
                            oval: {
                              strokecolor: "#123456",
                              strokeweight: "2pt",
                              style: { left: 300, top: 600, width: 200, height: 400 },
                            },
                          },
                          {
                            roundrect: {
                              fillcolor: "#ABCDEF",
                              style: { left: 100, top: 0, width: 100, height: 100 },
                            },
                          },
                        ],
                      },
                    },
                  ],
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline).toHaveLength(0);
    const drawing = para.drawings?.[0];
    if (!drawing) throw new Error("expected VML drawing");
    expect(drawing.anchor).toEqual({
      horizontal: { relative: "column", offsetPx: 16 },
      vertical: { relative: "paragraph", offsetPx: 20 },
    });
    const [textBox, shape, roundRect] = drawing.members;
    expect(textBox).toMatchObject({
      kind: "textBox",
      x: 0,
      y: 0,
      width: 40,
      height: 53.33333333333333,
    });
    if (textBox?.kind !== "textBox") throw new Error("expected textbox member");
    expect(textBox.blocks).toHaveLength(2);
    expect(textBox.blocks[1]?.kind === "paragraph" && textBox.blocks[1].inline[0]).toMatchObject({
      text: "second",
      style: { bold: true },
    });
    expect(shape).toMatchObject({
      kind: "shape",
      x: 40,
      y: 53.33333333333333,
      width: 40,
      height: 53.33333333333333,
      line: { px: 2.6666666666666665, color: "123456" },
    });
    expect(roundRect).toMatchObject({
      kind: "shape",
      preset: "roundRect",
      fill: "ABCDEF",
    });
  });

  it("inherits VML group coordinates for complex child paths", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                pict: {
                  children: [
                    {
                      group: {
                        coordorigin: "100,200",
                        coordsize: "400,800",
                        style: { width: "60pt", height: "80pt" },
                        children: [
                          {
                            polyline: {
                              points: "0,0 21600,21600",
                              style: { left: 100, top: 200, width: 200, height: 400 },
                            },
                          },
                        ],
                      },
                    },
                  ],
                },
              },
            ],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    const path = paragraph.drawings?.[0]?.members[0];
    expect(path).toMatchObject({
      kind: "path",
      x: 0,
      y: 0,
      width: 40,
      height: 53.33333333333333,
      d: "M 0 0 L 40 53.33333333333333",
    });
  });

  it("ignores VML groups with a non-positive coordinate extent", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                pict: {
                  children: [
                    {
                      group: {
                        coordsize: "0,0",
                        style: { width: "60pt", height: "80pt" },
                        children: [
                          {
                            shape: {
                              style: { left: 0, top: 0, width: 100, height: 100 },
                            },
                          },
                        ],
                      },
                    },
                  ],
                },
              },
            ],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(paragraph.drawings ?? []).toHaveLength(0);
    expect(paragraph.inline).toHaveLength(0);
  });

  it("projects VML horizontal rules as standalone line atoms", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                pict: {
                  children: [
                    {
                      rect: {
                        hr: true,
                        hrstd: true,
                        hralign: "center",
                        fillcolor: "#aca899",
                        stroked: false,
                        style: { width: 0, height: "1.5pt" },
                      },
                    },
                  ],
                },
              },
            ],
          },
        },
        {
          paragraph: {
            children: [
              {
                pict: {
                  children: [
                    {
                      rect: {
                        hr: true,
                        hrstd: true,
                        hralign: "center",
                        hrpct: 500,
                        fillcolor: "#aca899",
                        stroked: false,
                        style: { width: "226.8pt", height: "1.5pt" },
                      },
                    },
                  ],
                },
              },
            ],
          },
        },
        {
          paragraph: {
            children: [
              {
                pict: {
                  children: [
                    {
                      rect: {
                        hr: true,
                        hrstd: true,
                        hralign: "right",
                        hrpct: 250,
                        fillcolor: "#aca899",
                        stroked: false,
                        style: { width: "113.4pt", height: "1.5pt" },
                      },
                    },
                  ],
                },
              },
            ],
          },
        },
        {
          paragraph: {
            children: [
              {
                pict: {
                  children: [
                    {
                      rect: {
                        hr: true,
                        hrstd: true,
                        hrpct: 100,
                        fillcolor: "#aca899",
                        stroked: false,
                        style: { width: "45.35pt", height: "1.5pt" },
                      },
                    },
                  ],
                },
              },
            ],
          },
        },
      ]),
    );
    const rules = blocks.flatMap((block) => (block.kind === "paragraph" ? block.inline : []));
    expect(rules).toEqual([
      {
        kind: "horizontalRule",
        widthPx: 0,
        widthPercent: 100,
        heightPx: 2,
        color: "#aca899",
      },
      {
        kind: "horizontalRule",
        widthPx: 0,
        widthPercent: 50,
        heightPx: 2,
        color: "#aca899",
      },
      {
        kind: "horizontalRule",
        widthPx: 0,
        widthPercent: 25,
        heightPx: 2,
        color: "#aca899",
      },
      {
        kind: "horizontalRule",
        widthPx: 0,
        widthPercent: 10,
        heightPx: 2,
        color: "#aca899",
      },
    ]);
  });

  it("projects an absolute standalone VML textbox at its paragraph anchor", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                pict: {
                  children: [
                    {
                      roundrect: {
                        style: {
                          position: "absolute",
                          marginLeft: "48.75pt",
                          marginTop: "24.75pt",
                          width: "138pt",
                          height: "1in",
                          zIndex: 251658240,
                        },
                        textbox: {
                          txbxContent: "<w:p><w:r><w:t>legacy anchor</w:t></w:r></w:p>",
                        },
                      },
                    },
                  ],
                },
              },
            ],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(paragraph.drawings).toHaveLength(1);
    expect(paragraph.drawings?.[0]).toMatchObject({
      anchor: {
        horizontal: { relative: "column", offsetPx: 65 },
        vertical: { relative: "paragraph", offsetPx: 33 },
      },
      width: 184,
      height: 96,
      members: [{ kind: "textBox", preset: "roundRect", blocks: [{}] }],
    });
    expect(paragraph.inline).toHaveLength(0);
  });

  it("projects a VML rect textbox at its paragraph anchor", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                pict: {
                  children: [
                    {
                      rect: {
                        style: {
                          position: "absolute",
                          marginLeft: "12pt",
                          marginTop: "6pt",
                          width: "48pt",
                          height: "24pt",
                        },
                        textbox: {
                          txbxContent: "<w:p><w:r><w:t>rect textbox</w:t></w:r></w:p>",
                        },
                      },
                    },
                  ],
                },
              },
            ],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(paragraph.inline).toHaveLength(0);
    expect(paragraph.drawings?.[0]).toMatchObject({
      members: [{ kind: "textBox", preset: "rect", blocks: [{}] }],
    });
  });

  it("keeps explicitly non-absolute VML textbox text in flow", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                pict: {
                  children: [
                    {
                      shape: {
                        style: { position: "relative", width: "48pt", height: "24pt" },
                        textbox: {
                          txbxContent:
                            "<x:p><x:r><x:rPr><x:b/></x:rPr><x:t>inline textbox</x:t></x:r></x:p>",
                        },
                      },
                    },
                  ],
                },
              },
            ],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(paragraph.drawings ?? []).toHaveLength(0);
    expect(paragraph.inline).toMatchObject([
      { kind: "text", text: "inline textbox", style: { bold: true } },
    ]);
  });

  it("projects an OLE object's raster preview", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                object: {
                  width: "9.75pt",
                  height: "9pt",
                  iconImage: { type: "png", data: new Uint8Array([1, 2, 3]) },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    // 9.75pt × 9pt converts to EMU, then to the projection's 96-dpi pixels.
    expect(para.inline[0]).toEqual({
      kind: "picture",
      widthPx: 13,
      heightPx: 12,
      src: "data:image/png;base64,AQID",
    });
  });

  it("projects string OLE previews with numeric dimensions and a default type", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                object: {
                  width: 16,
                  height: 10,
                  iconImage: { data: "data:image/png;base64,AQID", type: "" },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline[0]).toMatchObject({
      kind: "picture",
      widthPx: 16,
      heightPx: 10,
      src: "data:image/png;base64,AQID",
    });
  });

  it("accepts Office image extensions when projecting an OLE preview", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                object: {
                  width: "1in",
                  height: "0.5in",
                  iconImage: { data: "AQID", type: "jpeg" },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline[0]).toMatchObject({
      kind: "picture",
      widthPx: 96,
      heightPx: 48,
      src: "data:image/jpeg;base64,AQID",
    });
  });

  it("projects an image-only legacy VML textbox without default paint", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                pict: {
                  children: [
                    {
                      shape: {
                        filled: false,
                        stroked: false,
                        style: { width: "100pt", height: "50pt" },
                        textbox: {
                          txbxContent:
                            '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/>' +
                            '<a:blip r:embed="{sample.png}"/></wp:inline></w:drawing></w:r></w:p>',
                        },
                      },
                    },
                  ],
                  media: [{ fileName: "sample.png", type: "png", data: new Uint8Array([1, 2, 3]) }],
                },
              },
            ],
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    const member = paragraph.drawings?.[0]?.members[0];
    if (member?.kind !== "textBox") throw new Error("expected text box");
    expect(member.blocks[0]).toMatchObject({
      align: "center",
      inline: [
        {
          heightPx: 48,
          kind: "picture",
          src: "data:image/png;base64,AQID",
          widthPx: 96,
        },
      ],
    });
    expect(member).not.toHaveProperty("fill");
    expect(member).not.toHaveProperty("line");
  });

  it("reads a continuous section mark from the following section", () => {
    const { sections } = projectDocument({
      sections: [
        {
          children: [
            { paragraph: { children: ["before"], spacing: { after: 240 } } },
            { paragraph: { children: [], spacing: { after: 600 } } },
          ],
        },
        { properties: { type: "continuous" }, children: [{ paragraph: { children: ["after"] } }] },
      ],
    });
    const [markBefore, mark] = sections[0].blocks;
    if (markBefore?.kind !== "paragraph" || mark?.kind !== "paragraph") {
      throw new Error("expected paragraph blocks");
    }
    expect(mark.sectionEnd).toBe("continuous");
    expect(markBefore.spacing?.afterPx).toBe(0);
    expect(mark.spacing?.afterPx).toBe(0);
    expect(sections[1].type).toBe("continuous");
  });

  it("carries a picture's a:xfrm flips into the inline and anchored projections", () => {
    // positionH has no "paragraph" token (ST_RelFromH) — column is the
    // horizontal base Word's own conversion writes.
    const floating = {
      horizontalPosition: { relative: "column", offset: 0 } satisfies HorizontalPositionOptions,
      verticalPosition: { relative: "paragraph", offset: 0 } satisfies VerticalPositionOptions,
    };
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                picture: {
                  type: "png",
                  data: "x",
                  transformation: {
                    width: 609600,
                    height: 457200,
                    flipHorizontal: true,
                    flipVertical: true,
                  },
                },
              },
              {
                picture: {
                  type: "png",
                  data: "x",
                  floating,
                  transformation: { width: 609600, height: 457200, flipHorizontal: true },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline[0]).toMatchObject({ flipH: true, flipV: true });
    expect(para.drawings?.[0]).toMatchObject({ flipH: true });
    expect(para.drawings?.[0]?.flipV).toBeUndefined();
  });

  it("carries a wps shape's transformation flips into the anchored projection", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wpsShape: {
                  children: [],
                  transformation: {
                    width: 914400,
                    height: 914400,
                    flipVertical: true,
                  },
                  geometry: "ellipse",
                  fill: { type: "solid", color: "4472C4" },
                  floating: {
                    horizontalPosition: {
                      relative: "column",
                      offset: 0,
                    } satisfies HorizontalPositionOptions,
                    verticalPosition: {
                      relative: "paragraph",
                      offset: 0,
                    } satisfies VerticalPositionOptions,
                  },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.drawings?.[0]).toMatchObject({ flipV: true });
    expect(para.drawings?.[0]?.flipH).toBeUndefined();
  });

  it("projects run color and underline/strike decorations", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              { text: "link", color: "0563C1", underline: { type: "single" } },
              { text: "plain" },
              { text: "cut", strike: true },
              { text: "none", color: "auto", underline: { type: "none" } },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const [link, plain, cut, none] = para.inline.map((i) => (i.kind === "text" ? i.style : null));
    expect(link?.color).toBe("0563C1");
    expect(link?.underline).toBe(true);
    expect(plain?.color).toBeUndefined();
    expect(plain?.underline).toBeUndefined();
    expect(cut?.strikethrough).toBe(true);
    // "auto" color carries no decoration; underline type none is an explicit
    // off (false) that also beats any inherited style underline.
    expect(none?.color).toBeUndefined();
    expect(none?.underline).toBe(false);
  });

  it("places a run break before its own text", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [{ text: "first" }, { text: "second", break: 1 }],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline.map((inline) => inline.kind)).toEqual(["text", "break", "text"]);
  });

  it("excludes hidden runs from projected inline content", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [{ text: "shown" }, { text: "secret", vanish: true }],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline.map((inline) => (inline.kind === "text" ? inline.text : null))).toEqual([
      "shown",
    ]);
  });

  it("excludes runs hidden by the paragraph style cascade", () => {
    const hiddenStyle: NonNullable<StylesOptions["paragraphStyles"]>[number] = {
      id: "HiddenParagraph",
      basedOn: "Normal",
      run: { vanish: true },
    };
    const projected = projectDocument({
      styles: { paragraphStyles: [hiddenStyle] },
      sections: [
        {
          children: [
            {
              paragraph: {
                style: "HiddenParagraph",
                children: [{ text: "secret" }],
              },
            },
          ],
        },
      ],
    }).sections[0]!;
    const paragraph = projected.blocks[0];
    expect(paragraph?.kind).toBe("paragraph");
    if (paragraph?.kind !== "paragraph") return;
    expect(paragraph.inline.filter((inline) => inline.kind === "text")).toHaveLength(0);
  });

  it("projects all-caps runs as their displayed uppercase text", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              { text: "Word", allCaps: true },
              { text: "word", allCaps: false },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline.map((inline) => (inline.kind === "text" ? inline.text : null))).toEqual([
      "WORD",
      "word",
    ]);
    expect(
      para.inline.map((inline) => (inline.kind === "text" ? inline.style.allCaps : null)),
    ).toEqual([true, false]);
  });

  it("projects small-caps letters as their displayed uppercase text", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              { text: "Word", smallCaps: true },
              { text: "word", smallCaps: false },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline.map((inline) => (inline.kind === "text" ? inline.text : null))).toEqual([
      "WORD",
      "word",
    ]);
    expect(
      para.inline.map((inline) => (inline.kind === "text" ? inline.style.smallCaps : null)),
    ).toEqual([true, false]);
  });

  it("projects paragraph frames as anchored text boxes", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: ["Hello frame"],
            border: {
              top: { style: "single", color: "auto", size: 12, space: 1 },
              right: { style: "single", color: "auto", size: 12, space: 1 },
              bottom: { style: "single", color: "auto", size: 12, space: 1 },
              left: { style: "single", color: "auto", size: 12, space: 1 },
            },
            frame: {
              wrap: "around",
              type: "absolute",
              position: { x: 3136, y: 348 },
              anchor: { horizontal: "page", vertical: "text" },
              space: { horizontal: 141, vertical: 0 },
              width: 5101,
              height: 2089,
            } satisfies FrameOptions,
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline).toHaveLength(0);
    expect(para.drawings).toHaveLength(1);
    expect(para.drawings?.[0]?.width).toBeCloseTo(5101 / 15, 5);
    expect(para.drawings?.[0]?.height).toBeCloseTo(2089 / 15, 5);
    expect(para.drawings?.[0]?.wrap).toBe("square");
    expect(para.drawings?.[0]?.anchor.horizontal).toEqual({
      relative: "page",
      offsetPx: 3136 / 15,
    });
    expect(para.drawings?.[0]?.anchor.vertical).toEqual({
      relative: "paragraph",
      offsetPx: 348 / 15,
    });
    const member = para.drawings?.[0]?.members[0];
    expect(member).toMatchObject({ kind: "textBox" });
    expect(member?.width).toBeCloseTo(5101 / 15, 5);
    expect(member?.height).toBeCloseTo(2089 / 15, 5);
    if (member?.kind !== "textBox") throw new Error("expected text box");
    expect(member.insets).toEqual({
      left: 0,
      right: 0,
      top: member.line?.px ?? 0,
      bottom: member.line?.px ?? 0,
    });
    expect(member.blocks[0]).toMatchObject({ inline: [{ kind: "text", text: "Hello frame" }] });
  });

  it("derives drop-cap frame geometry when explicit dimensions are omitted", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [{ text: "T", size: 48 }],
            frame: {
              type: "mixed",
              anchor: { horizontal: "margin", vertical: "text" },
              dropCap: "margin",
              lines: 3,
              wrap: "around",
            } satisfies FrameOptions,
          },
        },
      ]),
    );
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(paragraph.inline).toHaveLength(0);
    const drawing = paragraph.drawings?.[0];
    expect(drawing?.width).toBeCloseTo(64 * 0.62, 5);
    expect(drawing?.height).toBeCloseTo(64 * 0.7, 5);
    const member = drawing?.members[0];
    if (member?.kind !== "textBox") throw new Error("expected text box");
    expect(member.width).toBeCloseTo(64 * 0.62, 5);
    expect(member.height).toBeCloseTo(64 * 0.7, 5);
    expect(member.blocks[0]).toMatchObject({ inline: [{ kind: "text", text: "T" }] });
  });

  it("preserves parsed drop-cap line counts through a package round-trip", () => {
    const source = doc([
      {
        paragraph: {
          children: [{ text: "T", size: 48 }],
          frame: {
            type: "mixed",
            anchor: { horizontal: "margin", vertical: "text" },
            dropCap: "margin",
            lines: 3,
            wrap: "around",
          } satisfies FrameOptions,
        },
      },
    ]);
    const parsed = parseDocumentSync(new Uint8Array(generateDocumentSync(source) as Buffer));
    const blocks = oneSection(parsed).blocks;
    const drawing = blocks[0]?.kind === "paragraph" ? blocks[0].drawings?.[0] : undefined;
    expect(drawing?.height).toBeCloseTo(64 * 0.7, 5);
  });

  it("sizes drop caps by their span and wraps text at frame spacing", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [{ text: "T", size: 48 }],
            spacing: { line: 300, lineRule: "exact" },
            frame: {
              type: "mixed",
              anchor: { horizontal: "text", vertical: "text" },
              dropCap: "drop",
              lines: 3,
              wrap: "around",
              space: { horizontal: 300, vertical: 0 },
            } satisfies FrameOptions,
          },
        },
      ]),
    );
    const drawing = blocks[0]?.kind === "paragraph" ? blocks[0].drawings?.[0] : undefined;
    expect(drawing).toMatchObject({ height: 64 * 0.7, distances: { left: 20, right: 20 } });
  });

  it("maps aligned frames and notBeside wrap to top-and-bottom flow", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: ["Frame"],
            frame: {
              type: "mixed",
              position: { y: 5461 },
              alignment: { x: "center" },
              anchor: { horizontal: "margin", vertical: "text" },
              wrap: "notBeside",
              space: { horizontal: 142, vertical: 0 },
              width: 4060,
              height: 2353,
            } satisfies FrameOptions,
          },
        },
      ]),
    );
    const drawing = blocks[0]?.kind === "paragraph" ? blocks[0].drawings?.[0] : undefined;
    expect(drawing?.wrap).toBe("topAndBottom");
    expect(drawing?.anchor).toEqual({
      horizontal: { relative: "column", align: "center" },
      vertical: { relative: "paragraph", offsetPx: 5461 / 15 },
    });
  });

  it("numbers list markers in document order with per-format composition", () => {
    const numbered = (reference: string, level = 0): SectionChild => ({
      paragraph: { numbering: { reference, level }, children: ["x"] },
    });
    const { blocks } = oneSection({
      styles,
      numbering: {
        abstractNumberings: [
          {
            reference: "L",
            levels: [
              { level: 0, format: "decimal", text: "%1." },
              { level: 1, format: "lowerLetter", text: "%2)" },
              { level: 2, format: "chineseCounting", text: "%3、" },
            ],
          },
          { reference: "R", levels: [{ level: 0, format: "upperRoman", text: "(%1)" }] },
        ],
      },
      sections: [
        {
          children: [
            numbered("L"),
            numbered("L", 1),
            numbered("L", 2),
            numbered("L", 1),
            // A deeper level re-entered resets nothing above it; a new
            // reference counts independently.
            numbered("R"),
            numbered("L"),
          ],
        },
      ],
    });
    const markers = blocks.map((b) => {
      if (b?.kind !== "paragraph") throw new Error("expected paragraph");
      const first = b.inline[0];
      return first?.kind === "text" ? first.text : null;
    });
    expect(markers).toEqual(["1.", "a)", "一、", "b)", "(I)", "2."]);
  });

  it("projects STYLEREF numbering without literal level text", () => {
    const { blocks } = oneSection({
      numbering: {
        abstractNumberings: [
          {
            reference: "L",
            levels: [
              { level: 0, format: "decimal", text: "Chapter %1." },
              { level: 1, format: "decimal", text: "Section %1-%2." },
            ],
          },
        ],
      },
      sections: [
        {
          children: [
            { paragraph: { numbering: { reference: "L", level: 0 }, children: ["Chapter"] } },
            { paragraph: { numbering: { reference: "L", level: 1 }, children: ["Section"] } },
          ],
        },
      ],
    });
    const paragraphs = blocks.filter(
      (block): block is Extract<(typeof blocks)[number], { kind: "paragraph" }> =>
        block?.kind === "paragraph",
    );

    expect(paragraphs.map((block) => block.paragraphNumberFull)).toEqual([
      "Chapter 1",
      "Section 1-1",
    ]);
    expect(paragraphs.map((block) => block.paragraphNumberFullWithoutText)).toEqual(["1", "1-1"]);
  });

  it("converts exact/atLeast line rules and twip indents to px", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            spacing: { line: 400, lineRule: "exact", before: 100, after: 100 },
            indent: { left: 720, right: 360, firstLine: 480 },
            children: ["x"],
          },
        },
      ]),
    );
    const p = blocks[0];
    if (p?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(p.spacing!.lineHeight).toEqual({ rule: "exact", px: 400 / 15 });
    expect(p.spacing!.beforePx).toBeCloseTo(100 / 15, 5);
    expect(p.indent).toEqual({ leftPx: 48, rightPx: 24, firstLinePx: 32 });
  });

  it("honors alias references, start overrides, and level suffixes", () => {
    const numbered = (reference: string, level = 0): SectionChild => ({
      paragraph: { numbering: { reference, level }, children: ["item"] },
    });
    const { blocks } = oneSection({
      numbering: {
        abstractNumberings: [
          {
            reference: "primary",
            aliases: ["alias"],
            levels: [{ level: 0, format: "decimal", text: "%1.", start: 4, suffix: "space" }],
            overrideLevels: [{ num: 0, start: 10 }],
          },
        ],
      },
      sections: [{ children: [numbered("alias"), numbered("alias"), numbered("alias")] }],
    });
    const markers = blocks.map((block) => {
      if (block?.kind !== "paragraph") throw new Error("expected paragraph");
      const marker = block.inline[0];
      const separator = block.inline[1];
      return [marker?.kind === "text" ? marker.text : null, separator?.kind ?? null];
    });
    expect(markers).toEqual([
      ["10. ", "text"],
      ["11. ", "text"],
      ["12. ", "text"],
    ]);
  });

  it("preserves level indentation when only a start is overridden", () => {
    const { blocks } = oneSection({
      styles: {
        paragraphStyles: [{ id: "ListParagraph", paragraph: { indent: { left: 720 } } }],
      },
      numbering: {
        abstractNumberings: [
          {
            reference: "primary",
            levels: [
              {
                level: 0,
                format: "decimal",
                text: "%1.",
                paragraph: { indent: { left: 360, hanging: 360 } },
              },
            ],
            overrideLevels: [{ num: 0, start: 10 }],
          },
        ],
      },
      sections: [
        {
          children: [
            {
              paragraph: {
                style: "ListParagraph",
                numbering: { reference: "primary", level: 0 },
                children: ["item"],
              },
            },
          ],
        },
      ],
    });
    const block = blocks[0];
    if (block?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(block.indent).toEqual({ leftPx: 24, firstLinePx: -24 });
  });

  it("uses numbering-level tab stops for the list marker suffix", () => {
    const { blocks } = oneSection({
      numbering: {
        abstractNumberings: [
          {
            reference: "primary",
            levels: [
              {
                level: 0,
                format: "decimal",
                text: "%1.",
                paragraph: {
                  indent: { left: 720, hanging: 360 },
                  tabStops: [{ position: 720, type: "num" }],
                },
              },
            ],
          },
        ],
      },
      sections: [
        {
          children: [
            {
              paragraph: {
                numbering: { reference: "primary", level: 0 },
                children: ["A list paragraph that wraps onto a second line."],
              },
            },
          ],
        },
      ],
    });
    const block = blocks[0];
    if (block?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(block.tabStops).toEqual([{ positionPx: 0, type: "left" }]);
    expect(block.indent).toEqual({ leftPx: 48, firstLinePx: -24 });
  });

  it("lays out bidirectional paragraphs from the logical start edge", () => {
    const project = (alignment?: "start" | "end") =>
      oneSection(
        doc([
          {
            paragraph: {
              bidirectional: true,
              ...(alignment ? { alignment } : {}),
              children: ["text"],
            },
          },
        ]),
      ).blocks[0];
    const align = (alignment?: "start" | "end") => {
      const block = project(alignment);
      if (block?.kind !== "paragraph") throw new Error("expected paragraph");
      return block.align;
    };
    expect(align()).toBe("right");
    expect(align("start")).toBe("right");
    expect(align("end")).toBe("left");
  });

  it("resolves numbering indentation from canonical start aliases", () => {
    const { blocks } = oneSection({
      numbering: {
        abstractNumberings: [
          {
            reference: "primary",
            levels: [
              {
                level: 0,
                format: "bullet",
                text: "•",
                paragraph: { indent: { start: 360, hanging: 360 } },
              },
            ],
          },
        ],
      },
      sections: [
        {
          children: [
            {
              paragraph: {
                numbering: { reference: "primary", level: 0 },
                children: ["item"],
              },
            },
          ],
        },
      ],
    });
    const block = blocks[0];
    if (block?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(block.indent).toEqual({ leftPx: 24, firstLinePx: -24 });
  });

  it("displays an unreached ancestor level at its start value", () => {
    const child = (level: number): SectionChild => ({
      paragraph: { numbering: { reference: "primary", level }, children: ["item"] },
    });
    const { blocks } = oneSection({
      numbering: {
        abstractNumberings: [
          {
            reference: "primary",
            levels: [
              { level: 0, format: "decimal", text: "%1.", start: 10, suffix: "space" },
              { level: 1, format: "decimal", text: "%1.%2.", start: 1, suffix: "space" },
            ],
          },
        ],
      },
      sections: [{ children: [child(1), child(1), child(0)] }],
    });
    const markers = blocks.map((block) => {
      if (block?.kind !== "paragraph") throw new Error("expected paragraph");
      const marker = block.inline[0];
      return marker?.kind === "text" ? marker.text : null;
    });
    expect(markers).toEqual(["10.1. ", "10.2. ", "11. "]);
  });
});

describe("projectDocument blocks", () => {
  it("projects deeply nested tables without overflowing the call stack", () => {
    let nested: TableOptions = {
      rows: [{ cells: [{ children: [{ paragraph: { children: ["leaf"] } }] }] }],
    };
    for (let level = 0; level < 5000; level++) {
      nested = {
        rows: [{ cells: [{ children: [{ table: nested }] }] }],
      };
    }

    const { blocks } = oneSection(doc([{ table: nested }]));
    let current = blocks[0];
    let depth = 0;
    while (current?.kind === "table") {
      const child = current.rows[0]?.cells[0]?.blocks[0];
      current = child;
      depth++;
    }
    expect(depth).toBe(5001);
    expect(current?.kind).toBe("paragraph");
  });

  it("splits a paragraph at run-level page breaks into pageBreak blocks", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: ["before", { pageBreak: true }, "after", { pageBreak: true }],
          },
        },
      ]),
    );
    expect(blocks.map((b) => b.kind)).toEqual(["paragraph", "pageBreak", "paragraph", "pageBreak"]);
    // Each non-empty leg keeps its text. No empty tail paragraph: the
    // paragraph mark rides on the break's own line in Word ("———break———¶"),
    // so a trailing break must not open a blank row on the next page.
    const texts = blocks.map((b) =>
      b.kind === "paragraph"
        ? b.inline.map((i) => (i.kind === "text" ? i.text : "?")).join("")
        : "-",
    );
    expect(texts).toEqual(["before", "-", "after", "-"]);
  });

  it("drops the empty legs a break-only paragraph would produce", () => {
    const { blocks } = oneSection(doc([{ paragraph: { children: [{ pageBreak: true }] } }]));
    // Word renders the break row (break mark + paragraph mark together) on
    // the page the break closes — the next page starts clean, no blank row.
    expect(blocks.map((b) => b.kind)).toEqual(["pageBreak"]);
  });

  it("keeps a section mark after a section paragraph's trailing page break", () => {
    const { sections } = projectDocument({
      sections: [
        {
          children: [{ paragraph: { style: "Normal", children: ["before", { pageBreak: true }] } }],
        },
        { properties: { type: "continuous" }, children: [{ paragraph: { children: ["after"] } }] },
      ],
    });
    expect(sections[0].blocks.map((block) => block.kind)).toEqual(["paragraph", "pageBreak"]);
    const mark = sections[1].blocks[0];
    expect(mark?.kind).toBe("paragraph");
    if (mark?.kind !== "paragraph") throw new Error("expected section mark paragraph");
    expect(mark.inline).toHaveLength(0);
    expect(mark.styleId).toBe("Normal");
    expect(mark.defaultTextStyle?.sizePx).toBeCloseTo(16, 5);
    expect(mark.sectionEnd).toBe("continuous");
    expect(mark.spacing).toEqual({ beforePx: 0, afterPx: 0 });
  });

  it("keeps the first-line indent only on the leg before a break", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            indent: { firstLine: 480 },
            children: ["before", { pageBreak: true }, "after"],
          },
        },
      ]),
    );
    expect(blocks.map((b) => b.kind)).toEqual(["paragraph", "pageBreak", "paragraph"]);
    expect(blocks.map((b) => (b.kind === "paragraph" ? b.indent?.firstLinePx : undefined))).toEqual(
      [32, undefined, 0],
    );
  });

  it("keeps a pageBreakBefore paragraph as one block", () => {
    const { blocks } = oneSection(doc([{ paragraph: { children: ["x"], pageBreakBefore: true } }]));
    expect(blocks).toHaveLength(1);
    if (blocks[0]?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(blocks[0].pageBreakBefore).toBe(true);
  });

  it("projects paragraph shading, run highlight, and all four border edges", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [{ text: "hl", highlight: "darkGreen" }],
            shading: { fill: "DDEBF7", type: "clear" },
            border: {
              top: { style: "single", size: 4 },
              right: { style: "single", size: 8 },
              bottom: { style: "single", size: 4 },
              left: { style: "single", size: 8 },
            },
          },
        },
        { paragraph: { children: ["plain"], shading: { fill: "auto", type: "clear" } } },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.shadingFill).toBe("DDEBF7");
    expect(para.inline[0]).toMatchObject({ kind: "text", style: { highlight: "darkGreen" } });
    // All four edges reach the painter — the left/right rails used to stop at
    // the projection (only top/bottom were drawn).
    expect(Object.keys(para.borders ?? {}).sort()).toEqual(["bottom", "left", "right", "top"]);
    // fill "auto" carries no paintable fill — the cell-shading gate, shared.
    const plain = blocks[1];
    if (plain?.kind !== "paragraph") throw new Error("expected plain paragraph");
    expect(plain.shadingFill).toBeUndefined();
  });

  it("projects tables with converted geometry and threaded styles", () => {
    const { blocks } = oneSection(
      doc([
        {
          table: {
            width: { size: 50, type: "percent" },
            columnWidths: [3000, 1500],
            margins: { left: { size: 108, type: "twips" }, right: { size: 108, type: "twips" } },
            rows: [
              {
                height: { value: 600, rule: "atLeast" },
                tableHeader: true,
                cantSplit: true,
                cells: [
                  {
                    columnSpan: 2,
                    borders: { left: { style: "single", size: 8 } },
                    margins: { left: { size: 60, type: "twips" } },
                    children: [{ paragraph: { children: ["c"] } }],
                  },
                ],
              },
            ],
          },
        },
      ]),
    );
    const table = blocks[0];
    if (table?.kind !== "table") throw new Error("expected table");
    expect(table.width).toEqual({ type: "percent", percent: 50 });
    expect(table.columnWidthsPx).toEqual([200, 100]); // twips ÷ 15
    expect(table.cellInsets).toEqual({ left: 108 / 15, right: 108 / 15 });
    const row = table.rows[0];
    expect(row.height).toEqual({ rule: "atLeast", px: 40 });
    // w:tblHeader rides through so the flow can repeat the band on splits.
    expect(row.tableHeader).toBe(true);
    // w:cantSplit rides through so the flow moves the row whole (or force-
    // splits a row taller than a page).
    expect(row.cantSplit).toBe(true);
    const cell = row.cells[0];
    expect(cell.colspan).toBe(2);
    expect(cell.insets).toEqual({ left: 4 }); // cell's own tcMar wins per side
    expect(cell.borders?.left).toEqual({ style: "single", px: (8 / 8) * (4 / 3) });
    // Cell content projected as a paragraph through the same cascade.
    const para = cell.blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph in cell");
    expect(para.inline[0]).toMatchObject({ kind: "text", text: "c" });
  });

  it("uses cell widths when the table grid is omitted", () => {
    const { blocks } = oneSection(
      doc([
        {
          table: {
            tableGridOmitted: true,
            rows: [
              {
                cells: [
                  {
                    width: { size: 1500, type: "twips" },
                    children: [{ paragraph: { children: ["wide"] } }],
                  },
                ],
              },
            ],
          },
        },
      ]),
    );
    const table = blocks[0];
    if (table?.kind !== "table") throw new Error("expected table");
    expect(table.columnWidthsPx).toBeUndefined();
    expect(table.rows[0]?.cells[0]?.widthPx).toBe(100);
  });

  it("projects table indent (w:tblInd) to indentPx", () => {
    const { blocks } = oneSection(
      doc([
        {
          table: {
            indent: { size: 720, type: "twips" },
            columnWidths: [1500],
            rows: [{ cells: [{ children: [{ paragraph: { children: ["indented"] } }] }] }],
          },
        },
      ]),
    );
    const table = blocks[0];
    if (table?.kind !== "table") throw new Error("expected table");
    expect(table.indentPx).toBe(48); // 720 twips ÷ 15 = 48px
  });

  it("projects rows and cells wrapped by semantic SDT containers", () => {
    const { blocks } = oneSection(
      doc([
        {
          table: {
            columnWidths: [1500],
            rows: [
              {
                sdt: {
                  properties: { tag: "row-control" },
                  content: [
                    {
                      cells: [
                        {
                          sdt: {
                            properties: { tag: "cell-control" },
                            cells: [
                              {
                                children: [{ paragraph: { children: ["controlled"] } }],
                              },
                            ],
                          },
                        },
                      ],
                    },
                  ],
                },
              },
            ],
          } as never,
        },
      ]),
    );
    const table = blocks[0];
    if (table?.kind !== "table") throw new Error("expected table");
    expect(table.rows).toHaveLength(1);
    expect(table.rows[0].cells).toHaveLength(1);
    const paragraph = table.rows[0].cells[0].blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(paragraph.inline[0]).toMatchObject({ kind: "text", text: "controlled" });
  });

  it("folds horizontal merge continuations into their restart cell", () => {
    const cell = (text: string, horizontalMerge?: "restart" | "continue"): TableCellOptions => ({
      ...(horizontalMerge ? { horizontalMerge } : {}),
      children: text ? [{ paragraph: { children: [text] } }] : [],
    });
    const { blocks } = oneSection(
      doc([
        {
          table: {
            rows: [{ cells: [cell("wide", "restart"), cell("", "continue"), cell("end")] }],
          },
        },
      ]),
    );
    const table = blocks[0];
    if (table?.kind !== "table") throw new Error("expected table");
    expect(table.rows[0]?.cells).toHaveLength(2);
    expect(table.rows[0]?.cells[0]?.colspan).toBe(2);
    expect(table.rows[0]?.cells[1]?.colspan).toBeUndefined();
  });

  it("keeps negative table indents and drops non-dxa ones", () => {
    const build = (indent: Record<string, unknown>): number | undefined => {
      const { blocks } = oneSection(
        doc([
          {
            table: {
              indent,
              columnWidths: [1500],
              rows: [{ cells: [{ children: [{ paragraph: { children: ["x"] } }] }] }],
            } as never,
          },
        ]),
      );
      const table = blocks[0];
      if (table?.kind !== "table") throw new Error("expected table");
      return table.indentPx;
    };
    // Negative indents are legal (the table reaches into the leading margin).
    expect(build({ size: -720, type: "twips" })).toBe(-48);
    // Only dxa carries an absolute position — percent is not a twip count.
    expect(build({ size: 5000, type: "percent" })).toBeUndefined();
    expect(build({ type: "nil" })).toBeUndefined();
  });

  it("projects cell border colors, shading fills, and table-level borders", () => {
    const stylesWithTable: StylesOptions = {
      ...styles,
      tableStyles: [
        {
          id: "TableGrid",
          table: {
            borders: {
              top: { style: "single", color: "000000", size: 4 },
              insideHorizontal: { style: "single", color: "000000", size: 4 },
              insideVertical: { style: "single", color: "000000", size: 4 },
            },
          },
        },
      ],
    };
    const { blocks } = oneSection({
      styles: stylesWithTable,
      sections: [
        {
          children: [
            {
              table: {
                style: "TableGrid",
                borders: { bottom: { style: "double", color: "FF0000", size: 4 } },
                rows: [
                  {
                    cells: [
                      {
                        borders: { top: { style: "single", color: "00FF00", size: 8 } },
                        shading: { type: "clear", fill: "D9D9D9" },
                        children: [{ paragraph: { children: ["c"] } }],
                      },
                    ],
                  },
                ],
              },
            },
          ],
        },
      ],
    });
    const table = blocks[0];
    if (table?.kind !== "table") throw new Error("expected table");
    // Cell edge: color rides along; style-chain inside edges and the direct
    // bottom merge per side into the table-level defaults.
    const cell = table.rows[0].cells[0];
    expect(cell.borders?.top).toEqual({ style: "single", px: (8 / 8) * (4 / 3), color: "00FF00" });
    expect(cell.fill).toBe("D9D9D9");
    expect(table.borders?.top).toEqual({ style: "single", px: (4 / 8) * (4 / 3), color: "000000" });
    expect(table.borders?.bottom).toEqual({
      style: "double",
      px: (4 / 8) * (4 / 3),
      color: "FF0000",
    });
    expect(table.borders?.insideVertical).toEqual({
      style: "single",
      px: (4 / 8) * (4 / 3),
      color: "000000",
    });
  });

  it("projects table alignment from direct attributes and table styles", () => {
    const { blocks } = oneSection({
      styles: {
        ...styles,
        tableStyles: [
          {
            id: "StyledRight",
            table: {
              alignment: "right",
            },
          },
        ],
      },
      sections: [
        {
          children: [
            {
              table: {
                alignment: "center",
                rows: [{ cells: [{ children: [{ paragraph: { text: "centered" } }] }] }],
              },
            },
            {
              table: {
                style: "StyledRight",
                rows: [{ cells: [{ children: [{ paragraph: { text: "styled right" } }] }] }],
              },
            },
            {
              table: {
                alignment: "end",
                rows: [{ cells: [{ children: [{ paragraph: { text: "end" } }] }] }],
              },
            },
          ],
        },
      ],
    });
    expect(blocks[0]?.kind === "table" && blocks[0].align).toBe("center");
    expect(blocks[1]?.kind === "table" && blocks[1].align).toBe("right");
    expect(blocks[2]?.kind === "table" && blocks[2].align).toBe("right");
  });

  it("cascades table style paragraph spacing into cells", () => {
    const defaultSpacingStyles: StylesOptions = {
      ...styles,
      paragraphStyles: styles.paragraphStyles!.filter((style) => style.id !== "Normal"),
      default: {
        ...styles.default!,
        document: {
          ...styles.default!.document,
          paragraph: { spacing: { after: 160, line: 276, lineRule: "auto" } },
        },
      },
    };
    const { blocks } = oneSection({
      styles: {
        ...defaultSpacingStyles,
        tableStyles: [
          {
            id: "TableGrid",
            paragraph: { spacing: { after: 0, line: 240, lineRule: "auto" } },
          },
        ],
      },
      sections: [
        {
          children: [
            {
              table: {
                style: "TableGrid",
                rows: [{ cells: [{ children: [{ paragraph: { children: ["c"] } }] }] }],
              },
            },
          ],
        },
      ],
    });
    const table = blocks[0];
    if (table?.kind !== "table") throw new Error("expected table");
    const paragraph = table.rows[0].cells[0].blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(paragraph.spacing).toEqual({
      beforePx: 0,
      afterPx: 0,
      lineHeight: { rule: "multiple", factor: 1 },
    });
  });

  it("turns unprojectable body shapes into labeled placeholders and drops bookmarks", () => {
    const { blocks } = oneSection(
      doc([
        { bookmarkStart: { id: 1, name: "n" } },
        { rawXml: "<w:customWrap/>" },
        { toc: {} },
        { bookmarkEnd: { id: 1 } },
        { paragraph: { text: "after" } },
      ]),
    );
    expect(blocks).toHaveLength(3);
    expect(blocks[0]).toEqual({ kind: "placeholder", heightPx: 48, label: "rawXml" });
    expect(blocks[1]).toEqual({ kind: "placeholder", heightPx: 48, label: "toc" });
    expect(blocks[2]).toMatchObject({ kind: "paragraph" });
  });

  it("projects rendered TOC entries as real paragraphs", () => {
    const { blocks } = oneSection(
      doc([
        {
          toc: {
            entries: [
              {
                paragraph: {
                  style: "10",
                  tabStops: [{ position: 8504, type: "right", leader: "dot" }],
                  children: [
                    { complexField: { instruction: " HYPERLINK \\l _Toc1 ", result: "一、总则1" } },
                  ],
                },
              },
              {
                paragraph: {
                  children: [
                    { text: "二、范围" },
                    { pageBreak: true },
                    { text: "content after the cached TOC entry" },
                  ],
                },
              },
              { paragraph: { children: ["二、范围"] } },
            ],
          },
        },
      ]),
    );
    expect(blocks.map((block) => block.kind)).toEqual([
      "paragraph",
      "paragraph",
      "pageBreak",
      "paragraph",
      "paragraph",
    ]);
    expect(blocks[0]).toMatchObject({ kind: "paragraph" });
    // The HYPERLINK field projects its cached result as static text.
    expect(JSON.stringify(blocks[0])).toContain("一、总则1");
    expect(blocks[1]).toMatchObject({ kind: "paragraph" });
    expect(JSON.stringify(blocks[1])).toContain("二、范围");
  });

  it("projects TOC leading, shorthand entries, and trailing children", () => {
    const { blocks } = oneSection(
      doc([
        {
          toc: {
            leading: [{ paragraph: { text: "目录" } }],
            entries: [{ paragraph: "第一章" }],
            trailing: [{ paragraph: { text: "尾部" } }],
          },
        },
      ]),
    );
    expect(blocks).toHaveLength(3);
    expect(blocks.every((block) => block.kind === "paragraph")).toBe(true);
    expect(JSON.stringify(blocks)).toContain("目录");
    expect(JSON.stringify(blocks)).toContain("第一章");
    expect(JSON.stringify(blocks)).toContain("尾部");
  });

  it("projects block customXml children instead of replacing them with a placeholder", () => {
    const { blocks } = oneSection(
      doc([
        {
          customXml: {
            element: "wrapper",
            children: [{ paragraph: { text: "正文" } }],
          },
        },
      ]),
    );
    expect(blocks[0]?.kind).toBe("paragraph");
    expect(JSON.stringify(blocks[0])).toContain("正文");
  });
});

describe("projectDocument fields and furniture", () => {
  it("projects PAGE/NUMPAGES fields as dynamic atoms and other fields as cached text", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              { complexField: { instruction: "PAGE \\* MERGEFORMAT", result: "1" } },
              { complexField: { instruction: "NUMPAGES", result: "9" } },
              { simpleField: { instruction: "CREATEDATE", cachedValue: "2024-01-01" } },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const [page, numPages, created] = para.inline;
    // `text` is only a measuring placeholder — the painter swaps the live
    // number in per page; the cached "1"/"9" must NOT leak into the layout.
    expect(page).toMatchObject({ kind: "text", text: "0", field: "page" });
    expect(numPages).toMatchObject({ kind: "text", text: "0", field: "numPages" });
    expect(created).toMatchObject({ kind: "text", text: "2024-01-01" });
  });

  it("projects the first section's header/footer slots with placement flags", () => {
    const { furniture } = oneSection({
      styles,
      settings: { evenAndOddHeaders: true },
      sections: [
        {
          children: [],
          headers: { default: [{ paragraph: { children: ["head"] } }] },
          footers: { even: [{ paragraph: { children: ["foot"] } }] },
          properties: {
            titlePage: true,
            pageMargin: { header: 900, footer: 850 },
          },
        },
      ],
    });
    expect(furniture.header).toHaveLength(1);
    expect(furniture.header?.[0]).toMatchObject({ kind: "paragraph" });
    expect(furniture.evenFooter).toHaveLength(1);
    // Slots the document does not define stay undefined (paint-time fallback).
    expect(furniture.firstHeader).toBeUndefined();
    expect(furniture.evenHeader).toBeUndefined();
    expect(furniture.footer).toBeUndefined();
    expect(furniture.titlePage).toBe(true);
    expect(furniture.evenAndOddHeaders).toBe(true);
    expect(furniture.headerDistancePx).toBeCloseTo(900 / 15, 5);
    expect(furniture.footerDistancePx).toBeCloseTo(850 / 15, 5);
  });

  it("inherits the previous section's header/footer slots when a section lacks its own", () => {
    const multi: DocumentOptions = {
      styles,
      sections: [
        {
          children: [],
          headers: { default: [{ paragraph: { children: ["h0"] } }] },
          footers: {
            default: [{ paragraph: { children: ["f0"] } }],
            first: [{ paragraph: { children: ["f0-first"] } }],
          },
        },
        // No slots of its own — every slot links to the previous section.
        { children: [] },
        // An own slot breaks that one link; the rest stay linked.
        { children: [], headers: { first: [{ paragraph: { children: ["h2-first"] } }] } },
      ],
    };
    const sections = projectDocument(multi).sections;
    // Section 1 shows section 0's slots verbatim.
    expect(JSON.stringify(sections[1]!.furniture.footer)).toContain("f0");
    expect(JSON.stringify(sections[1]!.furniture.header)).toContain("h0");
    expect(JSON.stringify(sections[1]!.furniture.firstFooter)).toContain("f0-first");
    // Section 2 keeps its own first header and inherits the rest through the
    // chain (section 1's effective slots carry section 0's content).
    expect(JSON.stringify(sections[2]!.furniture.firstHeader)).toContain("h2-first");
    expect(JSON.stringify(sections[2]!.furniture.header)).toContain("h0");
    expect(JSON.stringify(sections[2]!.furniture.footer)).toContain("f0");
    // A slot the whole chain leaves undefined stays undefined.
    expect(sections[0]!.furniture.evenFooter).toBeUndefined();
    expect(sections[2]!.furniture.evenFooter).toBeUndefined();
  });

  it("projects w:pgBorders per side with display, offset and z-order", () => {
    const { pageBorders } = oneSection({
      styles,
      sections: [
        {
          children: [],
          properties: {
            pageBorders: {
              display: "notFirstPage",
              offsetFrom: "page",
              zOrder: "back",
              top: { style: "double", size: 4, color: "38761D", space: 24 },
              right: { style: "dashSmallGap", size: 8 },
              bottom: { style: "nil" },
            },
          },
        },
      ],
    });
    // w:sz counts 1/8 pt → px at 96 dpi.
    expect(pageBorders).toMatchObject({
      display: "notFirstPage",
      offsetFrom: "page",
      behind: true,
      top: { style: "double", widthPx: (4 / 8) * (96 / 72), color: "38761D", spacePt: 24 },
      right: { style: "dashSmallGap", widthPx: (8 / 8) * (96 / 72), spacePt: undefined },
    });
    // A nil side paints nothing and stays absent.
    expect(pageBorders?.bottom).toBeUndefined();
    expect(pageBorders?.left).toBeUndefined();
  });

  it("omits pageBorders when the section carries none or only nil sides", () => {
    expect(oneSection({ styles, sections: [{ children: [] }] }).pageBorders).toBeUndefined();
    expect(
      oneSection({
        styles,
        sections: [
          {
            children: [],
            properties: { pageBorders: { top: { style: "nil" }, left: { style: "none" } } },
          },
        ],
      }).pageBorders,
    ).toBeUndefined();
  });
});

describe("projectDocument drawings", () => {
  it("projects a wpg group into an anchored drawing with resolved child space", () => {
    const px = (emu: number): number => emu / 9525;
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wpgGroup: {
                  children: [
                    {
                      type: "png",
                      fileName: "image1.png",
                      data: new Uint8Array([105, 105]), // "ii" → base64 "aWk="
                      transformation: {
                        width: 500000,
                        height: 100000,
                        offset: { x: 200000, y: 60000 },
                        flipHorizontal: true,
                      },
                    },
                    {
                      type: "wps",
                      transformation: {
                        width: 100000,
                        height: 20000,
                        offset: { x: 300000, y: 0 },
                      },
                      data: {
                        geometry: "rect",
                        fill: { type: "solid", color: "FF0000" },
                        outline: { width: 12700, color: { value: "0000FF" } },
                        children: [],
                      },
                    },
                    {
                      type: "wps",
                      transformation: {
                        width: 100000,
                        height: 20000,
                        offset: { x: 300000, y: 0 },
                      },
                      // Custom geometry carries no canvas path — no member.
                      data: {
                        customGeometry: { pathList: [] },
                        fill: { type: "none" },
                        children: [],
                      },
                    },
                    {
                      type: "wps",
                      transformation: {
                        width: 100000,
                        height: 20000,
                        offset: { x: 300000, y: 0 },
                      },
                      // Published 0.12.3 parse bug: nested shape data stringified.
                      data: "[object Object]" as unknown as { children: never[] },
                    },
                  ],
                  transformation: { width: 1905000, height: 1905000 },
                  childOffsetX: 100000,
                  childOffsetY: 50000,
                  childExtentWidth: 1000000,
                  childExtentHeight: 200000,
                  floating: {
                    horizontalPosition: { relative: "column", offset: 47625 },
                    verticalPosition: { relative: "paragraph", offset: 95250 },
                  },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const drawing = para.drawings?.[0];
    if (!drawing) throw new Error("expected a drawing");
    // Anchor: column/paragraph relatives carry the EMU offsets as px.
    expect(drawing.anchor.horizontal).toEqual({ relative: "column", offsetPx: px(47625) });
    expect(drawing.anchor.vertical).toEqual({ relative: "paragraph", offsetPx: px(95250) });
    expect(drawing.width).toBeCloseTo(px(1905000), 5);
    // Child space resolved: sx = 1905000/1000000, sy = 1905000/200000.
    const [pic, shape] = drawing.members;
    if (pic?.kind !== "picture") throw new Error("expected picture member");
    expect(pic.x).toBeCloseTo(px((200000 - 100000) * 1.905), 5);
    expect(pic.y).toBeCloseTo(px((60000 - 50000) * 9.525), 5);
    expect(pic.width).toBeCloseTo(px(500000 * 1.905), 5);
    expect(pic.src).toBe("data:image/png;base64,aWk=");
    expect(pic.flipH).toBe(true);
    if (shape?.kind !== "shape") throw new Error("expected shape member");
    expect(shape.preset).toBe("rect");
    expect(shape.fill).toBe("FF0000");
    expect(shape.line).toEqual({ px: px(12700), color: "0000FF" });
    // customGeometry and stringified data members are skipped, not corrupted.
    expect(drawing.members).toHaveLength(2);
  });

  it("resolves positive relative drawing sizes against their section", () => {
    const { blocks } = oneSection(
      doc(
        [
          {
            paragraph: {
              children: [
                {
                  wpgGroup: {
                    children: [
                      {
                        type: "wps",
                        transformation: { width: 100000, height: 100000 },
                        data: {
                          geometry: "rect",
                          fill: { type: "solid", color: "FF0000" },
                          children: [],
                        },
                      },
                    ],
                    transformation: { width: 952500, height: 952500 },
                    floating: {
                      horizontalPosition: { relative: "page", offset: 0 },
                      verticalPosition: { relative: "page", offset: 0 },
                      horizontalSize: { relative: "page", percent: 50 },
                      verticalSize: { relative: "page", percent: 50 },
                    },
                  },
                },
              ],
            },
          },
        ],
        {
          pageSize: { width: 11906, height: 16838 },
          pageMargin: { top: 1440, right: 1800, bottom: 1440, left: 1800, gutter: 0 },
        },
      ),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const drawing = para.drawings?.[0];
    expect(drawing?.width).toBeCloseTo(793.7333333 / 2, 3);
    expect(drawing?.height).toBeCloseTo(1122.5333333 / 2, 3);
  });

  it("keeps the declared extent when relative size is Word's zero auto-size", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wpgGroup: {
                  children: [
                    {
                      type: "wps",
                      transformation: { width: 100000, height: 100000 },
                      data: {
                        geometry: "rect",
                        fill: { type: "solid", color: "FF0000" },
                        children: [],
                      },
                    },
                  ],
                  transformation: { width: 952500, height: 952500 },
                  floating: {
                    horizontalPosition: { relative: "page", offset: 0 },
                    verticalPosition: { relative: "page", offset: 0 },
                    horizontalSize: { relative: "page", percent: 0 },
                    verticalSize: { relative: "page", percent: 0 },
                  },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.drawings?.[0]).toMatchObject({ width: 100, height: 100 });
  });

  it("mirrors members of a flipH nested group within that group's box", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wpgGroup: {
                  children: [
                    {
                      type: "wpg",
                      transformation: {
                        width: 500000,
                        height: 100000,
                        offset: { x: 200000, y: 0 },
                        flipHorizontal: true,
                      },
                      childOffsetX: 0,
                      childOffsetY: 0,
                      childExtentWidth: 500000,
                      childExtentHeight: 100000,
                      children: [
                        {
                          type: "wps",
                          transformation: {
                            width: 250000,
                            height: 100000,
                            offset: { x: 0, y: 0 },
                          },
                          data: {
                            geometry: "rect",
                            fill: { type: "none" },
                            children: [],
                          },
                        },
                      ],
                    },
                  ],
                  transformation: { width: 1905000, height: 190500 },
                  childOffsetX: 100000,
                  childOffsetY: 0,
                  childExtentWidth: 1000000,
                  childExtentHeight: 100000,
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const member = para.drawings?.[0]?.members[0];
    if (member?.kind !== "shape") throw new Error("expected shape member");
    // Nested box: x = (200000-100000)×1.905 EMU = 20px, width = 100px. The
    // child's unmirrored [20,70) span reflects to [70,120) inside that box.
    expect(member.x).toBeCloseTo(70, 5);
    expect(member.width).toBeCloseTo(50, 5);
  });

  it("mirrors every member of a top-level flipH group within the drawing box", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wpgGroup: {
                  children: [
                    {
                      type: "wps",
                      transformation: {
                        width: 476250,
                        height: 190500,
                        offset: { x: 476250, y: 0 },
                      },
                      data: {
                        geometry: "rect",
                        fill: { type: "none" },
                        children: [],
                      },
                    },
                  ],
                  transformation: { width: 952500, height: 190500, flipHorizontal: true },
                  childOffsetX: 0,
                  childOffsetY: 0,
                  childExtentWidth: 952500,
                  childExtentHeight: 190500,
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const member = para.drawings?.[0]?.members[0];
    if (member?.kind !== "shape") throw new Error("expected shape member");
    // Box = 100×20px, children share its units 1:1. The child's unmirrored
    // [50,100) span reflects to [0,50) inside the box.
    expect(member.x).toBeCloseTo(0, 5);
    expect(member.width).toBeCloseTo(50, 5);
  });

  it("projects a wps text-box child's paragraphs through the style cascade", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wpgGroup: {
                  children: [
                    {
                      type: "wps",
                      transformation: {
                        width: 952500,
                        height: 95250,
                        offset: { x: 0, y: 0 },
                      },
                      data: {
                        geometry: "rect",
                        fill: { type: "none" },
                        bodyProperties: { lIns: 0, tIns: 0, rIns: 0, bIns: 0, anchor: "center" },
                        children: [{ alignment: "right", children: [{ text: "XX项目" }] }],
                      },
                    },
                  ],
                  transformation: { width: 952500, height: 190500 },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const box = para.drawings?.[0]?.members[0];
    if (box?.kind !== "textBox") throw new Error("expected textBox member");
    expect(box.anchor).toBe("center");
    expect(box.insets).toEqual({ left: 0, top: 0, right: 0, bottom: 0 });
    // No chOff/chExt: children live in the group's own units (1:1).
    expect(box.width).toBeCloseTo(952500 / 9525, 5);
    const inner = box.blocks[0];
    if (inner?.kind !== "paragraph") throw new Error("expected projected paragraph");
    expect(inner.align).toBe("right");
    expect(inner.inline[0]).toMatchObject({ kind: "text", text: "XX项目" });
  });

  it("projects standalone wps shape inline children as an implicit paragraph", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wpsShape: {
                  children: ["Vertical text Down"],
                  bodyProperties: { vertical: "vertical" },
                  transformation: { width: 952500, height: 1905000 },
                },
              } as ParagraphChild,
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const box = para.drawings?.[0]?.members[0];
    if (box?.kind !== "textBox") throw new Error("expected textBox member");
    expect(box.textVertical).toBe("vertical");
    const inner = box.blocks[0];
    if (inner?.kind !== "paragraph") throw new Error("expected projected paragraph");
    expect(inner.inline[0]).toMatchObject({ kind: "text", text: "Vertical text Down" });
  });

  it("maps every relativeFrom axis and the align/percent position forms", () => {
    const anchorOf = (h: HorizontalPositionOptions, v: VerticalPositionOptions) => {
      const { blocks } = oneSection(
        doc([
          {
            paragraph: {
              children: [
                {
                  wpgGroup: {
                    children: [],
                    transformation: { width: 9525, height: 9525 },
                    floating: { horizontalPosition: h, verticalPosition: v },
                  },
                },
              ],
            },
          },
        ]),
      );
      const para = blocks[0];
      if (para?.kind !== "paragraph") throw new Error("expected paragraph");
      return para.drawings?.[0]?.anchor;
    };
    // margin collapses onto the column axis; align rides along verbatim.
    expect(
      anchorOf({ relative: "margin", align: "center" }, { relative: "margin", align: "bottom" }),
    ).toEqual({
      horizontal: { relative: "column", align: "center" },
      vertical: { relative: "topMargin", align: "bottom" },
    });
    // page axis + percentOffset (thousandths of the reference extent).
    expect(
      anchorOf({ relative: "page", percentOffset: 50000 }, { relative: "page", offset: 9144 }),
    ).toEqual({
      horizontal: { relative: "page", percent: 50 },
      vertical: { relative: "page", offsetPx: 9144 / 9525 },
    });
    // Edge relatives + line→paragraph collapse.
    expect(anchorOf({ relative: "outsideMargin" }, { relative: "line" })).toEqual({
      horizontal: { relative: "rightMargin", offsetPx: 0 },
      vertical: { relative: "paragraph", offsetPx: 0 },
    });
  });

  it("flattens nested wpg groups through the composed child-space mapping", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wpgGroup: {
                  children: [
                    {
                      type: "wpg",
                      transformation: {
                        width: 476250,
                        height: 95250,
                        offset: { x: 190500, y: 0 },
                      },
                      childOffsetX: 100000,
                      childOffsetY: 0,
                      childExtentWidth: 238125,
                      childExtentHeight: 95250,
                      children: [
                        {
                          type: "wps",
                          transformation: {
                            width: 238125,
                            height: 95250,
                            offset: { x: 100000, y: 0 },
                          },
                          data: {
                            geometry: "line",
                            outline: {
                              width: 9525,
                              type: "solidFill",
                              color: { value: "C00000" },
                              dash: "sysDash",
                            },
                            children: [],
                          },
                        },
                      ],
                    },
                  ],
                  transformation: { width: 952500, height: 95250 },
                  childOffsetX: 0,
                  childOffsetY: 0,
                  childExtentWidth: 952500,
                  childExtentHeight: 95250,
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const [member] = para.drawings?.[0]?.members ?? [];
    // The nested line lands at its composed position: outer 20px + inner 0.
    if (member?.kind !== "path") throw new Error("expected path member");
    expect(member.x).toBeCloseTo(20, 5);
    expect(member.y).toBe(0);
    expect(member.width).toBeCloseTo(50, 5);
    expect(member.height).toBeCloseTo(10, 5);
    expect(member.d).toBe("M 0 0 L 50 10");
    expect(member.line).toMatchObject({ px: 1, color: "C00000", dash: "sysDash" });
  });

  it("projects custom geometry into a scaled SVG path member", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wpgGroup: {
                  children: [
                    {
                      type: "wps",
                      transformation: {
                        width: 952500,
                        height: 47625,
                        offset: { x: 0, y: 0 },
                      },
                      data: {
                        customGeometry: {
                          pathList: [
                            {
                              w: 100,
                              h: 50,
                              commands: [
                                { command: "moveTo", point: { x: "0", y: "25" } },
                                {
                                  command: "cubicBezTo",
                                  points: [
                                    { x: "10", y: "0" },
                                    { x: "20", y: "50" },
                                    { x: "30", y: "25" },
                                  ],
                                },
                                { command: "lineTo", point: { x: "100", y: "25" } },
                                { command: "close" },
                              ],
                            },
                          ],
                        },
                        fill: { type: "none" },
                        outline: {
                          width: 15875,
                          type: "solidFill",
                          color: { value: "7D181C" },
                          cap: "round",
                          join: "round",
                        },
                        children: [],
                      },
                    },
                  ],
                  transformation: { width: 952500, height: 47625 },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const [member] = para.drawings?.[0]?.members ?? [];
    if (member?.kind !== "path") throw new Error("expected path member");
    // Path space 100×50 → box 100×5 px: y coordinates scale ×0.1.
    expect(member.d).toBe("M 0 2.5 C 10 0 20 5 30 2.5 L 100 2.5 Z");
    expect(member.line).toEqual({ px: 15875 / 9525, color: "7D181C", cap: "round", join: "round" });
  });

  it("resolves object-shaped colors, srcRect crops, and broken svg gradients", () => {
    const svg =
      '<svg xmlns="http://www.w3.org/2000/svg"><defs><linearGradient id="wps{x}@#db8c90@#7d181c">' +
      '<stop offset="0" stop-color="#db8c90"/><stop offset="1" stop-color="#7d181c"/>' +
      "</linearGradient></defs>" +
      '<path fill="url(#wps{x}@#db8c90@#7d181c)" d="M0 0"/></svg>';
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                wpgGroup: {
                  children: [
                    {
                      type: "svg",
                      fileName: "band.svg",
                      data: new TextEncoder().encode(svg),
                      fallback: {
                        type: "png",
                        fileName: "band.png",
                        data: new Uint8Array([105]),
                        transformation: {
                          width: 95250,
                          height: 9525,
                          offset: { x: 0, y: 0 },
                        },
                      },
                      transformation: {
                        width: 95250,
                        height: 9525,
                        offset: { x: 0, y: 0 },
                      },
                    },
                    {
                      type: "png",
                      fileName: "stripes.png",
                      data: new Uint8Array([105]),
                      transformation: {
                        width: 95250,
                        height: 9525,
                        offset: { x: 0, y: 0 },
                      },
                      // Raw ST_Percentage ints, as office-open's wpg picture
                      // parse emits them (12632 = 12.632%).
                      sourceRectangle: { left: 12632, top: 34824, bottom: 36285 },
                    },
                    {
                      type: "wps",
                      transformation: {
                        width: 95250,
                        height: 9525,
                        offset: { x: 0, y: 0 },
                      },
                      data: {
                        geometry: "rect",
                        fill: { type: "solid", color: { value: "7D181C" } },
                        children: [
                          {
                            children: [
                              {
                                text: "XX项目",
                                color: { val: "FFFFFF", themeColor: "background1" },
                              },
                            ],
                          },
                        ],
                      },
                    },
                  ],
                  transformation: { width: 952500, height: 95250 },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const [band, stripes, box] = para.drawings?.[0]?.members ?? [];
    if (band?.kind !== "picture" || typeof band.src !== "string") {
      throw new Error("expected picture member");
    }
    // The WPS gradient survives with its stops — only the NCName-invalid id
    // is renamed (MS Office renders these as true gradients, and the browser
    // can too once the url() reference resolves).
    const decoded = atob(band.src.split(",")[1] ?? "");
    expect(decoded).toContain("linearGradient");
    expect(decoded).toContain('id="wpsGradient0"');
    expect(decoded).toContain("url(#wpsGradient0)");
    expect(decoded).toContain("#db8c90");
    expect(decoded).not.toContain("{");
    if (stripes?.kind !== "picture" || !stripes.crop) throw new Error("expected stripes member");
    const crop = stripes.crop;
    expect(crop.left).toBeCloseTo(0.12632, 5);
    expect(crop.top).toBeCloseTo(0.34824, 5);
    expect(crop.right).toBe(0);
    expect(crop.bottom).toBeCloseTo(0.36285, 5);
    if (box?.kind !== "textBox") throw new Error("expected textBox member");
    expect(box.blocks[0]).toMatchObject({
      kind: "paragraph",
      inline: [{ kind: "text", style: { color: "FFFFFF" } }],
    });
  });

  it("threads an inline picture's srcRect crop into the atom", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                picture: {
                  type: "png",
                  data: "eA",
                  transformation: { width: 609600, height: 152400 },
                  // Raw ST_Percentage int (37923 = 37.923%), as the parse emits.
                  sourceRectangle: { bottom: 37923 },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const pic = para.inline[0];
    if (pic?.kind !== "picture") throw new Error("expected picture atom");
    // The flat source paints only the visible remainder — the whole source
    // would stretch into the extent box instead.
    expect(pic.crop).toEqual({ left: 0, top: 0, right: 0, bottom: 0.37923 });
  });

  it("threads the anchor's wrap distances (floating margins) into the drawing", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                picture: {
                  type: "png",
                  data: "eA",
                  transformation: { width: 952500, height: 952500 },
                  floating: {
                    horizontalPosition: { relative: "column", offset: 0 },
                    verticalPosition: { relative: "paragraph", offset: 0 },
                    wrap: { type: "square", side: "right" },
                    margins: { left: 114300, right: 114300 },
                  },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const drawing = para.drawings?.[0];
    if (!drawing) throw new Error("expected a drawing");
    expect(drawing.wrap).toBe("square");
    expect(drawing.wrapSide).toBe("right");
    // 114300 EMU = 12 px at 96 dpi; unset sides stay undefined.
    expect(drawing.distances).toEqual({ left: 12, right: 12 });
  });

  it("keeps behindDoc drawings behind wrapped text", () => {
    const behindOf = (wrapType: "square" | "topAndBottom" | undefined): boolean | undefined => {
      const { blocks } = oneSection(
        doc([
          {
            paragraph: {
              children: [
                {
                  picture: {
                    type: "png",
                    data: "eA",
                    transformation: { width: 952500, height: 952500 },
                    floating: wrapType
                      ? {
                          horizontalPosition: { relative: "column", offset: 0 },
                          verticalPosition: { relative: "paragraph", offset: 0 },
                          wrap: { type: wrapType },
                          behindDocument: true,
                        }
                      : {
                          horizontalPosition: { relative: "column", offset: 0 },
                          verticalPosition: { relative: "paragraph", offset: 0 },
                          behindDocument: true,
                        },
                  },
                },
              ],
            },
          },
        ]),
      );
      const para = blocks[0];
      if (para?.kind !== "paragraph") throw new Error("expected paragraph");
      return para.drawings?.[0]?.behind;
    };
    expect(behindOf("square")).toBe(true);
    expect(behindOf("topAndBottom")).toBe(true);
    expect(behindOf(undefined)).toBe(true);
  });

  it("excludes a hidden floating drawing from layout and wrapping", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                picture: {
                  type: "png",
                  data: "eA",
                  transformation: { width: 952500, height: 952500 },
                  floating: {
                    hidden: true,
                    horizontalPosition: { relative: "column", offset: 0 },
                    verticalPosition: { relative: "paragraph", offset: 0 },
                    wrap: { type: "square" },
                  },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.drawings).toBeUndefined();
  });

  it("scales a wrapTight polygon out of the 21600 wrap space onto the extent", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              {
                picture: {
                  type: "png",
                  data: "eA",
                  transformation: { width: 432000, height: 216000 },
                  floating: {
                    horizontalPosition: { relative: "column", offset: 0 },
                    verticalPosition: { relative: "paragraph", offset: 0 },
                    wrap: {
                      type: "tight",
                      polygon: {
                        points: [
                          { x: 0, y: 0 },
                          { x: 21600, y: 0 },
                          { x: 21600, y: 21600 },
                        ],
                      },
                    },
                  },
                },
              },
            ],
          },
        },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const drawing = para.drawings?.[0];
    if (!drawing) throw new Error("expected a drawing");
    // 432000×216000 EMU = 45.3×22.7 px; the polygon maps onto it per axis.
    const contour = drawing.contour!;
    expect(contour).toHaveLength(3);
    expect(contour[1]!.x).toBeCloseTo(432000 / 9525, 3);
    expect(contour[2]!.x).toBeCloseTo(432000 / 9525, 3);
    expect(contour[2]!.y).toBeCloseTo(216000 / 9525, 3);
  });
});

describe("projectFlowBox", () => {
  it("derives the content box from A4 paper and margins", () => {
    const flow = projectFlowBox({
      pageSize: { width: 11906, height: 16838 },
      pageMargin: { top: 1440, bottom: 1440, left: 1800, right: 1800 },
    });
    expect(flow.pageWidthPx).toBeCloseTo(11906 / 15, 5);
    expect(flow.contentWidthPx).toBeCloseTo((11906 - 3600) / 15, 5);
    expect(flow.contentHeightPx).toBeCloseTo((16838 - 2880) / 15, 5);
    expect(flow.linePitchPx).toBeUndefined();
  });

  it("defaults to A4 portrait with zh-CN Normal margins when absent", () => {
    const flow = projectFlowBox(undefined);
    expect(flow.pageWidthPx).toBeCloseTo(11906 / 15, 5);
    expect(flow.contentWidthPx).toBeCloseTo((11906 - 3600) / 15, 5);
  });

  it("projects justified section alignment into vertical flow", () => {
    expect(projectFlowBox({ verticalAlign: "both" }).verticalAlign).toBe("both");
  });

  it("moves a top gutter into the vertical flow box", () => {
    const flow = projectFlowBox(
      {
        pageSize: { width: 12240, height: 15840 },
        pageMargin: {
          top: 1440,
          bottom: 1440,
          left: 1440,
          right: 1440,
          gutter: 720,
        },
      },
      { gutterAtTop: true },
    );
    expect(flow.contentLeftPx).toBeCloseTo(1440 / 15, 5);
    expect(flow.contentWidthPx).toBeCloseTo((12240 - 2880) / 15, 5);
    expect(flow.contentTopPx).toBeCloseTo((1440 + 720) / 15, 5);
    expect(flow.contentHeightPx).toBeCloseTo((15840 - 2880 - 720) / 15, 5);
  });

  it("carries mirrored margins into the page-dependent flow box", () => {
    const flow = projectFlowBox(
      {
        pageSize: { width: 12240, height: 15840 },
        pageMargin: { top: 1440, bottom: 1440, left: 2552, right: 1440 },
      },
      { mirrorMargins: true },
    );
    const evenPage = flowBoxForPage(flow, 1);
    expect(flow.mirrorMargins).toBe(true);
    expect(evenPage.contentLeftPx).toBeCloseTo(1440 / 15, 5);
    expect(evenPage.contentWidthPx).toBe(flow.contentWidthPx);
    expect(flowBoxForPage(flow, 0)).toBe(flow);
  });
});

describe("projectDocument inline containers", () => {
  const paraOf = (children: SectionChild[]): LayoutBlock[] =>
    projectDocument(doc(children)).sections[0]!.blocks;

  it("styles hyperlink runs through the Hyperlink character style, not the container", () => {
    const blocks = paraOf([
      {
        paragraph: {
          children: [
            {
              hyperlink: {
                url: "https://example.com",
                children: [
                  // A Word body link: the run carries w:rStyle "Hyperlink".
                  { text: "linked", style: "Hyperlink", bold: true },
                  // A TOC entry's hyperlink: no character style, plain look.
                  { text: "entry" },
                ],
              },
            },
            { text: "plain" },
          ],
        },
      },
    ]);
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const [linked, entry, plain] = para.inline;
    // The run's own bold wins; color/underline come from the Hyperlink style.
    expect(linked).toMatchObject({
      kind: "text",
      text: "linked",
      style: { bold: true, underline: true, color: "0563C1" },
    });
    // Word leaves TOC entry hyperlinks un-styled — plain text, no link look.
    expect(entry).toMatchObject({
      kind: "text",
      text: "entry",
      style: { color: undefined, underline: undefined },
    });
    expect(plain).toMatchObject({ kind: "text", text: "plain", style: { underline: undefined } });
  });

  it("lets an explicit run color beat the character style", () => {
    const blocks = paraOf([
      {
        paragraph: {
          children: [{ text: "recolor", style: "Hyperlink", color: "FF0000" }],
        },
      },
    ]);
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline[0]).toMatchObject({
      kind: "text",
      style: { color: "FF0000", underline: true },
    });
  });

  it("projects tracked insertions/deletions with Word's revision display", () => {
    const blocks = paraOf([
      {
        paragraph: {
          children: [
            {
              insertion: { id: 1, author: "A", date: "2026-01-01T00:00:00Z", children: ["added"] },
            },
            { text: " kept " },
            { deletion: { id: 2, author: "A", date: "2026-01-01T00:00:00Z", children: ["gone"] } },
          ],
        },
      },
    ]);
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    const [added, kept, gone] = para.inline;
    // First-author red: insertions underline, deletions strike (Word defaults).
    expect(added).toMatchObject({
      kind: "text",
      text: "added",
      style: { underline: true, strikethrough: undefined, color: "FF0000" },
    });
    expect(kept).toMatchObject({ kind: "text", text: " kept ", style: { color: undefined } });
    expect(gone).toMatchObject({
      kind: "text",
      text: "gone",
      style: { underline: undefined, strikethrough: true, color: "FF0000" },
    });
  });

  it("lets a run's explicit props beat the container preset", () => {
    const blocks = paraOf([
      {
        paragraph: {
          children: [
            {
              deletion: {
                id: 3,
                author: "A",
                date: "2026-01-01T00:00:00Z",
                children: [{ text: "red-strike", color: "008000" }],
              },
            },
          ],
        },
      },
    ]);
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline[0]).toMatchObject({
      kind: "text",
      style: { strikethrough: true, color: "008000" },
    });
  });

  it("merges a paragraph whose mark is tracked as deleted", () => {
    const children: SectionChild[] = [
      { paragraph: { children: [{ text: "split" }] } },
      { paragraph: { children: [{ text: "Paragraph." }] } },
    ];
    const first = children[0];
    if (!("paragraph" in first) || typeof first.paragraph === "string") {
      throw new Error("expected paragraph child");
    }
    first.paragraph.run = {
      deletion: { id: 4, author: "A", date: "2026-01-01T00:00:00Z" },
    };
    const merged = oneSection(doc(children)).blocks;
    expect(merged).toHaveLength(1);
    if (merged[0]?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(merged[0].inline.map((item) => (item.kind === "text" ? item.text : ""))).toEqual([
      "split",
      "Paragraph.",
    ]);

    const original = projectDocument(doc(children), { view: "original" }).sections[0]!.blocks;
    expect(original).toHaveLength(2);
  });
});

describe("projectDocument comment ranges", () => {
  const textsOf = (blocks: LayoutBlock[]): { text: string; commentIds?: number[] }[] => {
    const out: { text: string; commentIds?: number[] }[] = [];
    for (const b of blocks) {
      if (b.kind !== "paragraph") continue;
      for (const i of b.inline)
        if (i.kind === "text") out.push({ text: i.text, commentIds: i.commentIds });
    }
    return out;
  };

  it("tints only the atoms inside the comment range", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              { text: "before " },
              { commentRangeStart: { id: 7 } },
              { text: "marked" },
              { commentRangeEnd: { id: 7 } },
              { commentReference: 7 },
              { text: " after" },
            ],
          },
        },
      ]),
    );
    expect(textsOf(blocks)).toEqual([
      { text: "before " },
      { text: "marked", commentIds: [7] },
      { text: " after" },
    ]);
  });

  it("keeps a range open across paragraphs until its end marker", () => {
    const { blocks } = oneSection(
      doc([
        { paragraph: { children: [{ commentRangeStart: { id: 2 } }, { text: "head " }] } },
        { paragraph: { children: [{ text: "middle" }] } },
        {
          paragraph: {
            children: [{ text: " tail" }, { commentRangeEnd: { id: 2 } }, { text: " done" }],
          },
        },
      ]),
    );
    expect(textsOf(blocks)).toEqual([
      { text: "head ", commentIds: [2] },
      { text: "middle", commentIds: [2] },
      { text: " tail", commentIds: [2] },
      { text: " done" },
    ]);
  });

  it("sorts nested range ids and closes them independently", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              { commentRangeStart: { id: 9 } },
              { text: "a" },
              { commentRangeStart: { id: 4 } },
              { text: "b" },
              { commentRangeEnd: { id: 9 } },
              { text: "c" },
              { commentRangeEnd: { id: 4 } },
            ],
          },
        },
      ]),
    );
    expect(textsOf(blocks)).toEqual([
      { text: "a", commentIds: [9] },
      { text: "b", commentIds: [4, 9] },
      { text: "c", commentIds: [4] },
    ]);
  });
});

describe("projectDocument footnote references", () => {
  const textItems = (blocks: LayoutBlock[]): { text: string; verticalAlign?: string }[] => {
    const out: { text: string; verticalAlign?: string }[] = [];
    for (const b of blocks) {
      if (b.kind !== "paragraph") continue;
      for (const i of b.inline)
        if (i.kind === "text") out.push({ text: i.text, verticalAlign: i.style.verticalAlign });
    }
    return out;
  };

  it("numbers references in first-reference order as superscript ordinals", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              { text: "a" },
              { footnoteReference: 5 },
              { text: "b" },
              { footnoteReference: 2 },
            ],
          },
        },
        { paragraph: { children: [{ text: "c" }, { footnoteReference: 5 }, { text: "d" }] } },
      ]),
    );
    // Word's numbering: the Nth distinct note referenced shows N — note 5 was
    // referenced first (so it is "1"), note 2 second ("2"), and the repeat of
    // note 5 shows its original number again.
    expect(textItems(blocks)).toEqual([
      { text: "a" },
      { text: "1", verticalAlign: "superscript" },
      { text: "b" },
      { text: "2", verticalAlign: "superscript" },
      { text: "c" },
      { text: "1", verticalAlign: "superscript" },
      { text: "d" },
    ]);
  });

  it("accepts the option-object reference shape", () => {
    const { blocks } = oneSection(
      doc([{ paragraph: { children: [{ footnoteReference: { id: 3 } }] } }]),
    );
    expect(textItems(blocks)).toEqual([{ text: "1", verticalAlign: "superscript" }]);
  });

  it("renders custom marks without consuming automatic note numbering", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              { footnoteReference: { id: 8, customMarkFollows: true } },
              { symbolRun: { char: "F0A7", symbolFont: "Symbol" } },
              { text: "a" },
              { footnoteReference: 2 },
            ],
          },
        },
      ]),
    );
    expect(textItems(blocks)).toEqual([
      { text: "\uF0A7" },
      { text: "a" },
      { text: "1", verticalAlign: "superscript" },
    ]);
    const paragraph = blocks[0];
    if (paragraph?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(paragraph.inline[0]).toMatchObject({
      noteRef: { kind: "footnote", id: 8 },
      style: expect.objectContaining({ family: "Symbol" }),
    });
  });

  it("projects w:vertAlign runs at the raised/lowered style", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              { text: "up", verticalAlign: "superscript" },
              { text: "-" },
              { text: "down", verticalAlign: "subscript" },
            ],
          },
        },
      ]),
    );
    expect(textItems(blocks)).toEqual([
      { text: "up", verticalAlign: "superscript" },
      { text: "-" },
      { text: "down", verticalAlign: "subscript" },
    ]);
  });
});

describe("projectDocument endnote references", () => {
  const textItems = (blocks: LayoutBlock[]): { text: string; verticalAlign?: string }[] => {
    const out: { text: string; verticalAlign?: string }[] = [];
    for (const b of blocks) {
      if (b.kind !== "paragraph") continue;
      for (const i of b.inline)
        if (i.kind === "text") out.push({ text: i.text, verticalAlign: i.style.verticalAlign });
    }
    return out;
  };

  it("numbers references in first-reference order as lowercase Roman superscripts", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              { text: "a" },
              { endnoteReference: 5 },
              { text: "b" },
              { endnoteReference: 2 },
            ],
          },
        },
        { paragraph: { children: [{ text: "c" }, { endnoteReference: 5 }, { text: "d" }] } },
      ]),
    );
    // Word's endnote default numFmt is lowercase Roman: the Nth distinct note
    // referenced shows N (i, ii, …) — note 5 referenced first ("i"), note 2
    // second ("ii"), and the repeat of note 5 shows "i" again.
    expect(textItems(blocks)).toEqual([
      { text: "a" },
      { text: "i", verticalAlign: "superscript" },
      { text: "b" },
      { text: "ii", verticalAlign: "superscript" },
      { text: "c" },
      { text: "i", verticalAlign: "superscript" },
      { text: "d" },
    ]);
  });

  it("suppresses endnote numbers for custom marks", () => {
    const { blocks } = oneSection(
      doc([
        {
          paragraph: {
            children: [
              { endnoteReference: { id: 4, customMarkFollows: true } },
              { symbolRun: { char: "2022", symbolFont: "Symbol" } },
            ],
          },
        },
      ]),
    );
    expect(textItems(blocks)).toEqual([{ text: "•" }]);
  });

  it("attaches noteRef to reference text items", () => {
    const { blocks } = oneSection(doc([{ paragraph: { children: [{ footnoteReference: 7 }] } }]));
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    expect(para.inline[0]).toEqual({
      kind: "text",
      text: "1",
      style: expect.objectContaining({ verticalAlign: "superscript" }),
      noteRef: { kind: "footnote", id: 7, ordinal: 1 },
    });
  });

  it("projects footnote definitions with matching footnoteRef mark numbers", () => {
    const projected = projectDocument({
      sections: [
        {
          children: [
            {
              paragraph: {
                children: [{ text: "ref " }, { footnoteReference: 42 }],
              },
            },
          ],
        },
      ],
      footnotes: [
        {
          id: 42,
          children: [
            {
              paragraph: {
                style: "FootnoteText",
                children: [{ footnoteRef: true }, { text: " note text" }],
              },
            },
          ],
        },
      ],
    } as unknown as DocumentOptions);

    const section = projected.sections[0];
    expect(section.footnoteDefinitions).toBeDefined();
    const noteBlocks = section.footnoteDefinitions?.get(42);
    expect(noteBlocks).toHaveLength(1);
    const notePara = noteBlocks?.[0];
    if (notePara?.kind !== "paragraph") throw new Error("expected paragraph in note");
    expect(notePara.inline).toHaveLength(2);
    // footnoteRef projects ordinal 1 with Word's superscript mark look.
    expect(notePara.inline[0]).toEqual({
      kind: "text",
      text: "1",
      style: expect.objectContaining({ verticalAlign: "superscript" }),
    });
    expect(notePara.inline[1]).toEqual({
      kind: "text",
      text: " note text",
      style: expect.any(Object),
    });
  });

  it("places document-end notes after body content in reference order", () => {
    const projected = projectDocument({
      sections: [
        {
          children: [{ paragraph: { children: [{ text: "body" }, { endnoteReference: 8 }] } }],
        },
      ],
      endnotes: [
        { id: 8, children: ["first note"] },
        { id: 3, children: ["second note"] },
      ],
    });
    const blocks = projected.sections.flatMap((section) => section.blocks);
    const text = blocks.flatMap((block) =>
      block.kind === "paragraph"
        ? block.inline.flatMap((inline) => (inline.kind === "text" ? [inline.text] : []))
        : [],
    );

    expect(text).toEqual(["body", "i", "first note", "second note"]);
    expect(blocks.slice(-2).map((block) => block.kind)).toEqual(["paragraph", "paragraph"]);
  });
});

describe("projectDocument page background", () => {
  /** Minimal 8x8 1bpp BMP: BFHEADER + INFOHEADER + 2-entry palette +
   * 4-byte-padded rows. `rows` are top-down bit strings ("11000000"); rows
   * past the array end read as zero. */
  const tileBmp = (rows: string[]): Uint8Array => {
    const out = new Uint8Array(14 + 40 + 8 + 8 * 4);
    const view = new DataView(out.buffer);
    out[0] = 0x42;
    out[1] = 0x4d;
    view.setUint32(10, 62, true);
    view.setUint32(14, 40, true);
    view.setInt32(18, 8, true);
    view.setInt32(22, 8, true);
    view.setUint16(28, 1, true);
    view.setUint32(46, 2, true);
    for (let y = 0; y < 8; y++) {
      const bits = rows[7 - y]; // BMP rows are bottom-up
      if (bits) out[62 + y * 4] = parseInt(bits, 2);
    }
    return out;
  };
  const backgroundOf = (data: Uint8Array) => ({
    rawXml:
      '<w:background w:color="F9F1E2"><v:background>' +
      '<v:fill type="pattern" color2="#F9FBF8" r:id="{tile.bmp}"/>' +
      "</v:background></w:background>",
    rawMedia: [{ fileName: "tile.bmp", type: "bmp", data }],
  });

  it("averages a pattern tile into one flat color by bit coverage", () => {
    // One row "11000000": 2 set bits of 64 → coverage 1/32.
    const projected = projectDocument({
      ...doc([]),
      background: backgroundOf(tileBmp(["11000000"])),
    } as DocumentOptions).background;
    // (1/32)·F9FBF8 + (31/32)·F9F1E2 per channel, rounded.
    expect(projected?.color).toBe("F9F1E3");
  });

  it("keeps a plain w:color background untouched", () => {
    const projected = projectDocument({
      ...doc([]),
      background: backgroundOf(tileBmp([])),
    } as DocumentOptions).background;
    // All-zero tile: full coverage of the gap color — the flat base itself.
    expect(projected?.color).toBe("F9F1E2");
  });

  it("passes negative firstLine twips through unclamped", () => {
    const projected = projectDocument(
      doc([
        {
          paragraph: {
            indent: { left: 720, firstLine: -720 },
            children: ["Hanging indent with negative firstLine"],
          },
        },
      ]),
    );
    const [sec] = projected.sections;
    const [p] = sec.blocks;
    expect(p.kind).toBe("paragraph");
    if (p.kind === "paragraph") {
      expect(p.indent?.leftPx).toBe(48);
      expect(p.indent?.firstLinePx).toBe(-48);
    }
  });
});

describe("projectDocument preset geometry", () => {
  const floatingShape = (geometry: unknown, extra: Record<string, unknown> = {}) => ({
    wpsShape: {
      children: [],
      transformation: { width: 914400, height: 914400 },
      geometry,
      ...extra,
      floating: {
        horizontalPosition: { relative: "column", offset: 0 } satisfies HorizontalPositionOptions,
        verticalPosition: { relative: "paragraph", offset: 0 } satisfies VerticalPositionOptions,
      },
    },
  });
  const firstMember = (geometry: unknown, extra: Record<string, unknown> = {}) => {
    const { blocks } = oneSection(
      doc([
        // The geometry argument is a test variable, not a literal — the
        // ParagraphChild narrowing is asserted by the members it projects.
        { paragraph: { children: [floatingShape(geometry, extra) as ParagraphChild] } },
      ]),
    );
    const para = blocks[0];
    if (para?.kind !== "paragraph") throw new Error("expected paragraph");
    return para.drawings?.[0]?.members ?? [];
  };

  it("expands a non-box preset into a path member through the evaluator", () => {
    const [member] = firstMember("star5", { fill: { type: "solid", color: "FF0000" } });
    if (member?.kind !== "path") throw new Error("expected path member");
    // star5 at 96×96px — the upright star's tip touches the top-edge midpoint,
    // its lower outer points the bottom edge.
    expect(member.width).toBeCloseTo(96, 5);
    expect(member.d).toBe(
      "M 0 36.67 L 36.67 36.67 L 48 0 L 59.33 36.67 L 96 36.67 L 66.33 59.33 L 77.67 96 L 48 73.34 L 18.33 96 L 29.67 59.33 Z",
    );
    expect(member.fill).toBe("FF0000");
  });

  it("keeps the box-like presets as shape members", () => {
    const [member] = firstMember("rect");
    expect(member?.kind).toBe("shape");
    const [roundRect] = firstMember("roundRect");
    expect(roundRect?.kind).toBe("shape");
  });

  it("applies the document's avLst overrides over the preset defaults", () => {
    const [member] = firstMember({
      preset: "triangle",
      adjustmentValues: [{ name: "adj", formula: "val 25000" }],
    });
    if (member?.kind !== "path") throw new Error("expected path member");
    // adj 25000 moves the apex from the midpoint (48) to a quarter (24).
    expect(member.d).toMatch(/^M 0 96 L 24 0/);
  });

  it("falls back to the shape member for unknown preset tokens", () => {
    const [member] = firstMember("bogusPreset");
    expect(member?.kind).toBe("shape");
    expect(member).toMatchObject({ preset: "bogusPreset" });
  });

  it("splits a multi-path preset into fill-only and stroke-only members", () => {
    // can: the silhouette path carries fill only, the rim path stroke only —
    // and the stroke layer paints only when the shape declares an outline.
    const members = firstMember("can", {
      fill: { type: "solid", color: "4472C4" },
      outline: { width: 12700, type: "solidFill", color: { value: "1F3864" } },
    });
    expect(members).toHaveLength(2);
    if (members[0]?.kind !== "path" || members[1]?.kind !== "path") {
      throw new Error("expected path members");
    }
    expect(members[0]).toMatchObject({ fill: "4472C4" });
    expect(members[0].line).toBeUndefined();
    expect(members[1].fill).toBeUndefined();
    expect(members[1].line).toMatchObject({ color: "1F3864" });
  });

  it("expands a straight line's head/tail arrows into their own members", () => {
    const members = firstMember("line", {
      fill: { type: "none" },
      outline: {
        width: 12700,
        type: "solidFill",
        color: { value: "2F528F" },
        headEnd: { type: "arrow" },
        tailEnd: { type: "triangle" },
      },
    });
    // The segment plus one member per stamped end.
    expect(members).toHaveLength(3);
    if (members[1]?.kind !== "path" || members[2]?.kind !== "path") {
      throw new Error("expected arrow path members");
    }
    // Tail triangle at the segment's far corner (no flips → width,height);
    // filled with the line color — a separate member because the paint differs.
    expect(members[2].fill).toBe("2F528F");
    expect(members[2].x + members[2].width).toBeCloseTo(96, 1);
    expect(members[2].y + members[2].height).toBeCloseTo(96, 1);
    // Head open chevron at the origin corner: stroked, not filled.
    expect(members[1].fill).toBeUndefined();
    expect(members[1].line).toMatchObject({ color: "2F528F", px: 1.3333333333333333 });
    expect(members[1].x).toBeLessThanOrEqual(0.01);
    expect(members[1].y).toBeLessThanOrEqual(0.01);
  });

  it("keeps the arrows beside the text member when the shape carries a body", () => {
    // The editor's drag-drawn line inserts with an empty paragraph body, so
    // the arrows must survive the text-box branch too. The xfrm flips stay
    // out of the local geometry (the painter's mirror group owns them) — a
    // flipped line projects the same members as an unflipped one.
    const outline = {
      width: 12700,
      type: "solidFill" as const,
      color: { value: "2F528F" },
      headEnd: { type: "arrow" },
      tailEnd: { type: "triangle" },
    };
    const flipped = firstMember("line", {
      children: [{ type: "paragraph" } as never],
      transformation: { width: 914400, height: 914400, flipVertical: true },
      outline,
    });
    const plain = firstMember("line", {
      children: [{ type: "paragraph" } as never],
      transformation: { width: 914400, height: 914400 },
      outline,
    });
    expect(flipped).toEqual(plain);
    expect(flipped[0]?.kind).toBe("textBox");
    expect(flipped).toHaveLength(3);
    if (flipped[1]?.kind !== "path" || flipped[2]?.kind !== "path") {
      throw new Error("expected arrow path members");
    }
    // Head chevron at the origin corner (stroked), tail triangle at the far
    // corner (filled with the line color).
    expect(flipped[1].fill).toBeUndefined();
    expect(flipped[1].x).toBeLessThanOrEqual(0.01);
    expect(flipped[1].y).toBeLessThanOrEqual(0.01);
    expect(flipped[2].fill).toBe("2F528F");
    expect(flipped[2].x + flipped[2].width).toBeCloseTo(96, 1);
    expect(flipped[2].y + flipped[2].height).toBeCloseTo(96, 1);
  });
});
