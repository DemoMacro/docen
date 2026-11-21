import type { LayoutMathPart } from "@docen/layout";
import { ptToPx } from "@docen/layout";

type RecordValue = Record<string, unknown>;
type MathPath = Array<string | number>;

interface MathFlow {
  width: number;
  height: number;
  parts: LayoutMathPart[];
}

interface MathVisualStyle {
  fontFamily?: string;
  color?: string;
  italic?: boolean;
  bold?: boolean;
  script?: string;
  sizePx?: number;
}

const SCRIPT_EXCEPTIONS: Record<string, Record<string, string>> = {
  script: {
    B: "ℬ",
    E: "ℰ",
    F: "ℱ",
    H: "ℋ",
    I: "ℐ",
    L: "ℒ",
    M: "ℳ",
    R: "ℛ",
    e: "ℯ",
    g: "ℊ",
    l: "ℓ",
    o: "ℴ",
  },
  fraktur: { C: "ℭ", H: "ℌ", I: "ℑ", R: "ℜ", Z: "ℨ" },
  "double-struck": {
    C: "ℂ",
    H: "ℍ",
    N: "ℕ",
    P: "ℙ",
    Q: "ℚ",
    R: "ℝ",
    Z: "ℤ",
  },
};

const SCRIPT_RANGES: Record<string, { upper: number; lower: number; digit?: number }> = {
  script: { upper: 0x1d49c, lower: 0x1d4b6 },
  fraktur: { upper: 0x1d504, lower: 0x1d51e },
  "double-struck": { upper: 0x1d538, lower: 0x1d552, digit: 0x1d7d8 },
  "sans-serif": { upper: 0x1d5a0, lower: 0x1d5ba, digit: 0x1d7e2 },
  monospace: { upper: 0x1d670, lower: 0x1d68a, digit: 0x1d7f6 },
};

function isRecord(value: unknown): value is RecordValue {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function textOf(value: unknown): string {
  if (typeof value === "string") return value;
  if (!isRecord(value)) return "";
  if (typeof value.text === "string") return value.text;
  if (Array.isArray(value.children)) return value.children.map(textOf).join("");
  return "";
}

function childrenOf(value: RecordValue): unknown[] {
  return Array.isArray(value.children) ? value.children : [];
}

function numberOf(value: unknown): number | undefined {
  return typeof value === "number" && Number.isFinite(value) ? value : undefined;
}

function colorOf(value: unknown): string | undefined {
  if (typeof value === "string" && value !== "auto") return value.replace(/^#/, "");
  if (isRecord(value) && typeof value.val === "string" && value.val !== "auto") {
    return value.val.replace(/^#/, "");
  }
  return undefined;
}

function scriptText(text: string, script: string | undefined): string {
  const range = script ? SCRIPT_RANGES[script] : undefined;
  if (!range) return text;
  const exceptions = SCRIPT_EXCEPTIONS[script!];
  return Array.from(text, (character) => {
    const exception = exceptions?.[character];
    if (exception) return exception;
    const code = character.codePointAt(0)!;
    if (code >= 65 && code <= 90) return String.fromCodePoint(range.upper + code - 65);
    if (code >= 97 && code <= 122) return String.fromCodePoint(range.lower + code - 97);
    if (range.digit != null && code >= 48 && code <= 57)
      return String.fromCodePoint(range.digit + code - 48);
    return character;
  }).join("");
}

function visualStyleOf(value: RecordValue): MathVisualStyle {
  const mathProperties = isRecord(value.properties) ? value.properties : {};
  const controlProperties = isRecord(value.controlProperties) ? value.controlProperties : {};
  const inheritedRunProperties = isRecord(controlProperties.runProperties)
    ? controlProperties.runProperties
    : {};
  const runProperties = {
    ...inheritedRunProperties,
    ...(isRecord(value.runProperties) ? value.runProperties : {}),
  };
  const style = mathProperties.style;
  const script =
    typeof mathProperties.script === "string" && mathProperties.script in SCRIPT_RANGES
      ? mathProperties.script
      : undefined;
  const bold =
    runProperties.bold === undefined
      ? style === "bold" || style === "boldItalic"
      : runProperties.bold === true;
  const italic =
    runProperties.italic === undefined
      ? mathProperties.normal === true || mathProperties.literal === true || script === "roman"
        ? false
        : style === "italic" || style === "boldItalic"
      : runProperties.italic === true;
  const font = runProperties.font;
  const fontFamily =
    typeof font === "string"
      ? font
      : isRecord(font)
        ? typeof font.ascii === "string"
          ? font.ascii
          : typeof font.hAnsi === "string"
            ? font.hAnsi
            : undefined
        : undefined;
  const sizePt = numberOf(runProperties.size);
  return {
    ...(fontFamily ? { fontFamily } : {}),
    ...(colorOf(runProperties.color) ? { color: colorOf(runProperties.color) } : {}),
    ...(style ? { bold, italic } : {}),
    ...(script ? { script } : {}),
    ...(runProperties.bold !== undefined ? { bold } : {}),
    ...(runProperties.italic !== undefined ? { italic } : {}),
    ...(sizePt != null ? { sizePx: ptToPx(sizePt) } : {}),
  };
}

function textFlow(
  value: string,
  size: number,
  style: MathVisualStyle = {},
  sourcePath?: MathPath,
): MathFlow {
  const fontSize = style.sizePx ?? size;
  const text = scriptText(value, style.script);
  return {
    width: Math.max(fontSize * 0.5, Array.from(text).length * fontSize * 0.62),
    height: fontSize * 1.25,
    parts:
      value || sourcePath
        ? [
            {
              text,
              ...(sourcePath ? { sourcePath } : {}),
              xPx: 0,
              yPx: 0,
              fontSizePx: fontSize,
              ...(style.italic != null ? { italic: style.italic } : {}),
              ...(style.fontFamily ? { fontFamily: style.fontFamily } : {}),
              ...(style.color ? { color: style.color } : {}),
              ...(style.bold != null ? { bold: style.bold } : {}),
            },
          ]
        : [],
  };
}

function styleFlow(flow: MathFlow, style: MathVisualStyle, size: number): MathFlow {
  const scale = style.sizePx != null ? style.sizePx / size : 1;
  return {
    width: flow.width * scale,
    height: flow.height * scale,
    parts: flow.parts.map((part) => ({
      ...part,
      ...(style.script ? { text: scriptText(part.text, style.script) } : {}),
      xPx: part.xPx * scale,
      yPx: part.yPx * scale,
      ...(part.lineEndX != null ? { lineEndX: part.lineEndX * scale } : {}),
      ...(part.lineEndY != null ? { lineEndY: part.lineEndY * scale } : {}),
      fontSizePx: part.fontSizePx * scale,
      ...(part.fontFamily == null && style.fontFamily ? { fontFamily: style.fontFamily } : {}),
      ...(part.color == null && style.color ? { color: style.color } : {}),
      ...(part.italic == null && style.italic != null ? { italic: style.italic } : {}),
      ...(part.bold == null && style.bold != null ? { bold: style.bold } : {}),
    })),
  };
}

function place(flow: MathFlow, x: number, y: number): LayoutMathPart[] {
  return flow.parts.map((part) => ({
    ...part,
    xPx: part.xPx + x,
    yPx: part.yPx + y,
    ...(part.lineEndX != null ? { lineEndX: part.lineEndX + x } : {}),
    ...(part.lineEndY != null ? { lineEndY: part.lineEndY + y } : {}),
  }));
}

function sequence(values: unknown[], size: number, basePath: MathPath = []): MathFlow {
  let x = 0;
  let height = size * 1.25;
  const parts: LayoutMathPart[] = [];
  values.forEach((value, index) => {
    const flow = inputFlow(value, size, [...basePath, index]);
    parts.push(...place(flow, x, 0));
    x += flow.width;
    if (index < values.length - 1) x += size * 0.12;
    height = Math.max(height, flow.height);
  });
  return { width: Math.max(x, size * 0.5), height, parts };
}

function joinFlows(flows: MathFlow[], size: number): MathFlow {
  let x = 0;
  let height = size * 1.25;
  const parts: LayoutMathPart[] = [];
  flows.forEach((flow, index) => {
    parts.push(...place(flow, x, 0));
    x += flow.width;
    if (index < flows.length - 1) x += size * 0.12;
    height = Math.max(height, flow.height);
  });
  return { width: Math.max(x, size * 0.5), height, parts };
}

function linePart(
  x: number,
  y: number,
  lineEndX: number,
  lineEndY: number,
  size: number,
): LayoutMathPart {
  return { text: "", xPx: x, yPx: y, fontSizePx: size, lineEndX, lineEndY };
}

function limitFlow(base: MathFlow, limit: MathFlow, size: number, upper: boolean): MathFlow {
  const width = Math.max(base.width, limit.width);
  const gap = size * 0.12;
  const baseY = upper ? limit.height + gap : 0;
  const limitY = upper ? 0 : base.height + gap;
  return {
    width,
    height: base.height + limit.height + gap,
    parts: [
      ...place(base, (width - base.width) / 2, baseY),
      ...place(limit, (width - limit.width) / 2, limitY),
    ],
  };
}

function stack(rows: MathFlow[], size: number): MathFlow {
  const width = Math.max(size * 0.5, ...rows.map((row) => row.width));
  let y = 0;
  const parts: LayoutMathPart[] = [];
  rows.forEach((row, index) => {
    parts.push(...place(row, (width - row.width) / 2, y));
    y += row.height;
    if (index < rows.length - 1) y += size * 0.22;
  });
  return { width, height: Math.max(y, size * 1.25), parts };
}

function fractionFlow(value: RecordValue, size: number, path: MathPath): MathFlow {
  const numerator = sequence(Array.isArray(value.numerator) ? value.numerator : [], size * 0.82, [
    ...path,
    "numerator",
  ]);
  const denominator = sequence(
    Array.isArray(value.denominator) ? value.denominator : [],
    size * 0.82,
    [...path, "denominator"],
  );
  const width = Math.max(numerator.width, denominator.width) + size * 0.35;
  const numeratorY = 0;
  const lineY = numerator.height + size * 0.06;
  const denominatorY = lineY + size * 0.16;
  return {
    width,
    height: denominatorY + denominator.height,
    parts: [
      ...place(numerator, (width - numerator.width) / 2, numeratorY),
      ...(value.fractionType === "noBar"
        ? []
        : [
            {
              text: "",
              xPx: size * 0.12,
              yPx: lineY,
              fontSizePx: size,
              lineEndX: width - size * 0.12,
              lineEndY: lineY,
              strokeWidthPx: 1,
            },
          ]),
      ...place(denominator, (width - denominator.width) / 2, denominatorY),
    ],
  };
}

function scriptFlow(value: RecordValue, size: number, both: boolean, path: MathPath): MathFlow {
  const base = sequence(Array.isArray(value.children) ? value.children : [], size, [
    ...path,
    "children",
  ]);
  const sup = sequence(Array.isArray(value.superScript) ? value.superScript : [], size * 0.7, [
    ...path,
    "superScript",
  ]);
  const sub = sequence(Array.isArray(value.subScript) ? value.subScript : [], size * 0.7, [
    ...path,
    "subScript",
  ]);
  const top = both || value.superScript ? sup.height * 0.45 : 0;
  const bottom = both || value.subScript ? sub.height * 0.45 : 0;
  const scriptX = base.width + size * 0.05;
  return {
    width: scriptX + Math.max(both ? sup.width : sup.width, sub.width),
    height: top + base.height + bottom,
    parts: [
      ...place(base, 0, top),
      ...(value.superScript ? place(sup, scriptX, 0) : []),
      ...(value.subScript ? place(sub, scriptX, top + base.height - sub.height * 0.45) : []),
    ],
  };
}

function preScriptFlow(value: RecordValue, size: number, path: MathPath): MathFlow {
  const base = sequence(Array.isArray(value.children) ? value.children : [], size, [
    ...path,
    "children",
  ]);
  const sup = sequence(Array.isArray(value.superScript) ? value.superScript : [], size * 0.7, [
    ...path,
    "superScript",
  ]);
  const sub = sequence(Array.isArray(value.subScript) ? value.subScript : [], size * 0.7, [
    ...path,
    "subScript",
  ]);
  const scriptWidth = Math.max(sup.width, sub.width);
  const top = sup.height * 0.45;
  const bottom = sub.height * 0.45;
  return {
    width: scriptWidth + base.width + size * 0.05,
    height: top + base.height + bottom,
    parts: [
      ...place(sup, (scriptWidth - sup.width) / 2, 0),
      ...place(sub, (scriptWidth - sub.width) / 2, top + base.height - sub.height * 0.45),
      ...place(base, scriptWidth + size * 0.05, top),
    ],
  };
}

function naryFlow(value: RecordValue, size: number, symbol: string, path: MathPath): MathFlow {
  const properties = isRecord(value.properties) ? value.properties : {};
  const operator = textFlow(symbol, size * 1.25);
  const body = sequence(Array.isArray(value.children) ? value.children : [], size, [
    ...path,
    "children",
  ]);
  const sub =
    properties.hideSubscript === true || !Array.isArray(value.subScript)
      ? { width: 0, height: 0, parts: [] }
      : sequence(value.subScript, size * 0.66, [...path, "subScript"]);
  const sup =
    properties.hideSuperscript === true || !Array.isArray(value.superScript)
      ? { width: 0, height: 0, parts: [] }
      : sequence(value.superScript, size * 0.66, [...path, "superScript"]);
  const underOver = properties.limitLocation === "undOvr";
  if (underOver) {
    const operatorWidth = Math.max(operator.width, sub.width, sup.width);
    const operatorHeight = sup.height + operator.height + sub.height;
    return {
      width: operatorWidth + size * 0.12 + body.width,
      height: Math.max(operatorHeight, body.height),
      parts: [
        ...place(sup, (operatorWidth - sup.width) / 2, 0),
        ...place(operator, (operatorWidth - operator.width) / 2, sup.height),
        ...place(sub, (operatorWidth - sub.width) / 2, sup.height + operator.height),
        ...place(body, operatorWidth + size * 0.12, (operatorHeight - body.height) / 2),
      ],
    };
  }
  const result: MathFlow = {
    width: operator.width + Math.max(sub.width, sup.width) + size * 0.12 + body.width,
    height: Math.max(
      operator.height,
      sup.height * 0.45 + operator.height + sub.height * 0.45,
      body.height,
    ),
    parts: [
      ...place(operator, 0, sup.height * 0.45),
      ...place(sup, operator.width + size * 0.04, 0),
      ...place(
        sub,
        operator.width + size * 0.04,
        sup.height * 0.45 + operator.height - sub.height * 0.45,
      ),
      ...place(body, operator.width + Math.max(sub.width, sup.width) + size * 0.12, 0),
    ],
  };
  return result;
}

function delimiterFlow(
  value: unknown,
  size: number,
  left: string,
  right: string,
  path: MathPath,
): MathFlow {
  const record = isRecord(value) ? value : undefined;
  const children = Array.isArray(value) ? value : record?.children;
  const elements = record?.elements;
  const properties = isRecord(record?.properties) ? record.properties : {};
  left = typeof properties.beginCharacter === "string" ? properties.beginCharacter : left;
  right = typeof properties.endCharacter === "string" ? properties.endCharacter : right;
  const separator =
    typeof properties.separatorCharacter === "string" ? properties.separatorCharacter : ",";
  const groups = Array.isArray(elements)
    ? elements.flatMap((group, index) =>
        index === 0
          ? [sequence(Array.isArray(group) ? group : [], size, [...path, "elements", index])]
          : [
              textFlow(separator, size),
              sequence(Array.isArray(group) ? group : [], size, [...path, "elements", index]),
            ],
      )
    : [sequence(Array.isArray(children) ? children : [], size, [...path, "children"])];
  const body = joinFlows(groups, size);
  const delimiterSize = properties.grow === false ? size : Math.max(size, body.height);
  const leftFlow = textFlow(left, delimiterSize);
  const rightFlow = textFlow(right, delimiterSize);
  return {
    width: leftFlow.width + body.width + rightFlow.width,
    height: Math.max(body.height, leftFlow.height, rightFlow.height),
    parts: [
      ...place(leftFlow, 0, 0),
      ...place(body, leftFlow.width, 0),
      ...place(rightFlow, leftFlow.width + body.width, 0),
    ],
  };
}

function matrixFlow(value: RecordValue, size: number, path: MathPath): MathFlow {
  const rows = Array.isArray(value.rows) ? value.rows : [];
  const properties = isRecord(value.properties) ? value.properties : {};
  const cells = rows.map((row, rowIndex) =>
    (Array.isArray(row) ? row : []).map((cell, cellIndex) => {
      const cellPath = [...path, "rows", rowIndex, cellIndex];
      return Array.isArray(cell)
        ? sequence(cell, size * 0.86, cellPath)
        : inputFlow(cell, size * 0.86, cellPath);
    }),
  );
  const columnCount = Math.max(0, ...cells.map((row) => row.length));
  const widths = Array.from({ length: columnCount }, (_, column) =>
    Math.max(size * 0.5, ...cells.map((row) => row[column]?.width ?? size * 0.5)),
  );
  const spacingValue = numberOf(properties.columnSpacing) ?? numberOf(properties.columnGap);
  const spacing =
    spacingValue != null ? Math.max(size * 0.12, spacingValue * size * 0.01) : size * 0.35;
  const columnOffsets: number[] = [];
  const columnAlignments: Array<string | undefined> = [];
  const columnRules = Array.isArray(properties.columns) ? properties.columns : [];
  for (const rule of columnRules) {
    if (!isRecord(rule)) continue;
    const count = numberOf(rule.count) ?? 0;
    for (let index = 0; index < count && columnAlignments.length < columnCount; index++) {
      columnAlignments.push(
        typeof rule.justification === "string" ? rule.justification : undefined,
      );
    }
  }
  let x = 0;
  widths.forEach((width, index) => {
    columnOffsets.push(x);
    x += width + (index < widths.length - 1 ? spacing : 0);
  });
  const rowsOut: MathFlow[] = cells.map((row) => {
    const height = Math.max(size * 1.25, ...row.map((cell) => cell.height));
    const parts: LayoutMathPart[] = [];
    row.forEach((cell, column) => {
      const align = columnAlignments[column];
      const offset =
        align === "right"
          ? widths[column]! - cell.width
          : align === "center"
            ? (widths[column]! - cell.width) / 2
            : 0;
      parts.push(...place(cell, columnOffsets[column]! + offset, (height - cell.height) / 2));
    });
    return { width: x, height, parts };
  });
  return stack(rowsOut, size);
}

function inputFlow(value: unknown, size: number, path: MathPath): MathFlow {
  if (typeof value === "string") return textFlow(value, size, {}, path);
  if (!isRecord(value)) return textFlow("□", size);
  if (typeof value.text === "string")
    return textFlow(value.text, size, visualStyleOf(value), [...path, "text"]);
  if (isRecord(value.fraction)) return fractionFlow(value.fraction, size, [...path, "fraction"]);
  if (isRecord(value.superScript))
    return scriptFlow(value.superScript, size, false, [...path, "superScript"]);
  if (isRecord(value.subScript))
    return scriptFlow(value.subScript, size, false, [...path, "subScript"]);
  if (isRecord(value.subSuperScript))
    return scriptFlow(value.subSuperScript, size, true, [...path, "subSuperScript"]);
  if (isRecord(value.preSubSuperScript))
    return preScriptFlow(value.preSubSuperScript, size, [...path, "preSubSuperScript"]);
  if (isRecord(value.radical)) {
    const radical = value.radical;
    const radicalPath = [...path, "radical"];
    const body = sequence(Array.isArray(radical.children) ? radical.children : [], size, [
      ...radicalPath,
      "children",
    ]);
    const degreeValues = Array.isArray(radical.degree) ? radical.degree : [];
    const radicalProperties = isRecord(radical.properties) ? radical.properties : {};
    const showDegree = radicalProperties.hideDegree !== true && degreeValues.length > 0;
    const degree = showDegree
      ? sequence(degreeValues, size * 0.62, [...radicalPath, "degree"])
      : { width: 0, height: 0, parts: [] };
    return {
      width: degree.width * 0.6 + size * 0.8 + body.width,
      height: Math.max(body.height, degree.height + size * 0.3),
      parts: [
        ...place(degree, 0, 0),
        ...place(textFlow("√", size * 1.2), degree.width * 0.6, degree.height * 0.2),
        ...place(body, degree.width * 0.6 + size * 0.8, 0),
        {
          text: "",
          xPx: degree.width * 0.6 + size * 0.8,
          yPx: 0,
          fontSizePx: size,
          lineEndX: degree.width * 0.6 + size * 0.8 + body.width,
          lineEndY: 0,
          strokeWidthPx: 1,
        },
      ],
    };
  }
  if (isRecord(value.sum)) return naryFlow(value.sum, size, "∑", [...path, "sum"]);
  if (isRecord(value.integral)) return naryFlow(value.integral, size, "∫", [...path, "integral"]);
  if (isRecord(value.nary))
    return naryFlow(
      value.nary,
      size,
      typeof value.nary.character === "string" ? value.nary.character : "∑",
      [...path, "nary"],
    );
  if (isRecord(value.function)) {
    const functionPath = [...path, "function"];
    const name = sequence(Array.isArray(value.function.name) ? value.function.name : [], size, [
      ...functionPath,
      "name",
    ]);
    const body = sequence(
      Array.isArray(value.function.children) ? value.function.children : [],
      size,
      [...functionPath, "children"],
    );
    return {
      width: name.width + body.width,
      height: Math.max(name.height, body.height),
      parts: [...place(name, 0, 0), ...place(body, name.width, 0)],
    };
  }
  if (isRecord(value.limitLower)) {
    const limitPath = [...path, "limitLower"];
    const base = sequence(
      Array.isArray(value.limitLower.children) ? value.limitLower.children : [],
      size,
      [...limitPath, "children"],
    );
    const limit = sequence(
      Array.isArray(value.limitLower.limit) ? value.limitLower.limit : [],
      size * 0.68,
      [...limitPath, "limit"],
    );
    return limitFlow(base, limit, size, false);
  }
  if (isRecord(value.limitUpper)) {
    const limitPath = [...path, "limitUpper"];
    const base = sequence(
      Array.isArray(value.limitUpper.children) ? value.limitUpper.children : [],
      size,
      [...limitPath, "children"],
    );
    const limit = sequence(
      Array.isArray(value.limitUpper.limit) ? value.limitUpper.limit : [],
      size * 0.68,
      [...limitPath, "limit"],
    );
    return limitFlow(base, limit, size, true);
  }
  if (isRecord(value.matrix)) return matrixFlow(value.matrix, size, [...path, "matrix"]);
  if ("roundBrackets" in value)
    return delimiterFlow(value.roundBrackets, size, "(", ")", [...path, "roundBrackets"]);
  if ("squareBrackets" in value)
    return delimiterFlow(value.squareBrackets, size, "[", "]", [...path, "squareBrackets"]);
  if ("curlyBrackets" in value)
    return delimiterFlow(value.curlyBrackets, size, "{", "}", [...path, "curlyBrackets"]);
  if ("angledBrackets" in value)
    return delimiterFlow(value.angledBrackets, size, "⟨", "⟩", [...path, "angledBrackets"]);
  if (isRecord(value.borderBox)) {
    const boxPath = [...path, "borderBox"];
    const body = sequence(
      Array.isArray(value.borderBox.children) ? value.borderBox.children : [],
      size,
      [...boxPath, "children"],
    );
    const properties = isRecord(value.borderBox.properties) ? value.borderBox.properties : {};
    const parts = [...body.parts];
    if (properties.hideTop !== true) parts.push(linePart(0, 0, body.width, 0, size));
    if (properties.hideBottom !== true)
      parts.push(linePart(0, body.height, body.width, body.height, size));
    if (properties.hideLeft !== true) parts.push(linePart(0, 0, 0, body.height, size));
    if (properties.hideRight !== true)
      parts.push(linePart(body.width, 0, body.width, body.height, size));
    if (properties.strikeHorizontal === true)
      parts.push(linePart(0, body.height / 2, body.width, body.height / 2, size));
    if (properties.strikeVertical === true)
      parts.push(linePart(body.width / 2, 0, body.width / 2, body.height, size));
    if (properties.strikeDiagonalUp === true)
      parts.push(linePart(0, body.height, body.width, 0, size));
    if (properties.strikeDiagonalDown === true)
      parts.push(linePart(0, 0, body.width, body.height, size));
    return {
      ...body,
      parts,
    };
  }
  if (isRecord(value.box))
    return sequence(Array.isArray(value.box.children) ? value.box.children : [], size, [
      ...path,
      "box",
      "children",
    ]);
  if (isRecord(value.groupChr)) {
    const groupPath = [...path, "groupChr"];
    const body = sequence(childrenOf(value.groupChr), size, [...groupPath, "children"]);
    const properties = isRecord(value.groupChr.properties) ? value.groupChr.properties : {};
    const symbol = textFlow(
      typeof properties.character === "string" ? properties.character : "⌒",
      size,
    );
    const lower = properties.position === "bot";
    const symbolX = (body.width - symbol.width) / 2;
    const gap = size * 0.05;
    return {
      width: Math.max(body.width, symbol.width),
      height: body.height + symbol.height + gap,
      parts: lower
        ? [...place(body, 0, 0), ...place(symbol, symbolX, body.height + gap)]
        : [...place(symbol, symbolX, 0), ...place(body, 0, symbol.height + gap)],
    };
  }
  if (isRecord(value.phant))
    return sequence(Array.isArray(value.phant.children) ? value.phant.children : [], size, [
      ...path,
      "phant",
      "children",
    ]);
  if (isRecord(value.eqArr))
    return stack(
      (Array.isArray(value.eqArr.rows) ? value.eqArr.rows : []).map((row, index) =>
        sequence(row, size, [...path, "eqArr", "rows", index]),
      ),
      size,
    );
  if (isRecord(value.accent)) {
    const accentPath = [...path, "accent"];
    const body = sequence(childrenOf(value.accent), size, [...accentPath, "children"]);
    const mark = textFlow(
      typeof value.accent.accentCharacter === "string" ? value.accent.accentCharacter : "ˆ",
      size * 0.72,
    );
    const gap = size * 0.03;
    return {
      width: Math.max(body.width, mark.width),
      height: body.height + mark.height + gap,
      parts: [
        ...place(mark, (body.width - mark.width) / 2, 0),
        ...place(body, 0, mark.height + gap),
      ],
    };
  }
  if (isRecord(value.bar)) {
    const body = sequence(childrenOf(value.bar), size, [...path, "bar", "children"]);
    const lineY = value.bar.type === "bot" ? body.height + size * 0.04 : 0;
    return {
      width: body.width,
      height: body.height + (value.bar.type === "bot" ? size * 0.1 : size * 0.04),
      parts: [...body.parts, linePart(0, lineY, body.width, lineY, size)],
    };
  }
  if ("argumentControlProperties" in value) return { width: 0, height: 0, parts: [] };
  if (Array.isArray(value.children)) {
    return styleFlow(
      sequence(value.children, size, [...path, "children"]),
      visualStyleOf(value),
      size,
    );
  }
  return textFlow(textOf(value) || "□", size);
}

function plainText(value: unknown): string {
  if (typeof value === "string") return value;
  if (Array.isArray(value)) return value.map(plainText).join("");
  if (!isRecord(value)) return "";
  const key = Object.keys(value).find(
    (name) => name !== "properties" && name !== "controlProperties",
  );
  if (!key) return "";
  const child = value[key];
  if (typeof child === "string") return child;
  if (Array.isArray(child)) return child.map(plainText).join("");
  if (isRecord(child))
    return Object.entries(child)
      .filter(
        ([name]) =>
          name !== "properties" &&
          name !== "controlProperties" &&
          name !== "runProperties" &&
          name !== "fractionType" &&
          !name.endsWith("ArgumentProperties"),
      )
      .map(([, nested]) => plainText(nested))
      .join("");
  return "";
}

export function projectMath(
  math: RecordValue,
  sizePx: number,
): { label: string; widthPx: number; heightPx: number; parts: LayoutMathPart[] } {
  const equations = Array.isArray(math.equations) ? math.equations : [];
  const rows = equations.map((equation, equationIndex) => {
    const row = sequence(Array.isArray(equation) ? equation : [], sizePx);
    return {
      ...row,
      parts: row.parts.map((part) => ({ ...part, equationIndex })),
    };
  });
  const flow = stack(rows.length > 0 ? rows : [textFlow("fx", sizePx)], sizePx);
  return {
    label: plainText(math) || "fx",
    widthPx: flow.width + 2,
    heightPx: flow.height + 2,
    parts: flow.parts,
  };
}
