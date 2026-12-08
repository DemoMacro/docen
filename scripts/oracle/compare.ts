import type { GraphicsItem, StructuredPdf, StructuredTextLine } from "./pdf";

export const ORACLE_CONSENSUS_RATIO = 0.95;
export const DOCUMENT_PASS_RATIO = 0.95;
export const POSITION_TOLERANCE = 0.03;
/** A coalesced oracle row starts at its bullet; a projection extractor may emit
 *  that bullet separately, so its text row starts at the bullet's right edge. */
const BULLET_PREFIX_TOLERANCE = 0.05;

export interface DocumentComparison {
  score: number;
  pageCount: boolean;
  pageGeometryRatio: number;
  graphicsRatio: number;
  expectedLines: number;
  actualLines: number;
  matchedLines: number;
  failures: string[];
}

export interface OracleReview {
  decision: "pass" | "oracle-split" | "fail";
  oracleAgreement: number;
  wordVote: boolean;
  wpsVote: boolean;
  word: DocumentComparison;
  wps: DocumentComparison;
}

function normalizedText(value: string): string {
  return (
    value
      // PDF extractors often recover extra spaces at glyph boundaries: Word's
      // "end-user" arrives as "end - user" and a line-final period as " . ".
      // Repeated tab-leader glyphs are decoration, not document text.
      .replace(/[.\u00B7_-]{2,}/g, "")
      .replace(/\s*([-\u2010-\u2015/'’])\s*/g, "$1")
      .replace(/\s*([.,;:!?)]|[\]}”])\s*/g, "$1")
      .replace(/\s*([→←])\s*/g, "$1")
      .replace(/\s+/g, " ")
      .trim()
      .toLowerCase()
  );
}

/** Private-use glyphs are rendered from symbol-font encodings; PDF extractors
 *  recover different code points (and sometimes split them into extra runs).
 *  Compare the surrounding text and treat PUA as glyph-only decoration. */
function semanticText(value: string): string {
  return normalizedText(value.replace(/\uF0B7/g, "\u2022").replace(/[\uE000-\uF8FF]/g, " "));
}

function equivalentText(left: string, right: string): boolean {
  if (semanticText(left) === semanticText(right)) return true;
  const stripBullet = (value: string) => value.replace(/^\s*[•\u26AB\uE000-\uF8FF]\s*/, "");
  if (stripBullet(left) !== left || stripBullet(right) !== right) {
    if (semanticText(stripBullet(left)) === semanticText(stripBullet(right))) return true;
  }
  return semanticText(left).replace(/\s+/g, "") === semanticText(right).replace(/\s+/g, "");
}

function isBulletPrefixProjection(expected: string): boolean {
  return /^\s*[•\u26AB\uE000-\uF8FF]/.test(expected);
}

function comparableLines(lines: readonly StructuredTextLine[]): StructuredTextLine[] {
  return lines.filter(
    (line) =>
      !(
        line.marker &&
        (line.markerKind ?? (/^(page|column) break$/.test(line.text) ? "break" : "bullet")) ===
          "break"
      ) && semanticText(line.text) !== "",
  );
}

function pageRatio(left: StructuredPdf, right: StructuredPdf): number {
  const count = Math.min(left.pages.length, right.pages.length);
  if (count === 0) return 0;
  let identical = 0;
  for (let index = 0; index < count; index += 1) {
    const expected = left.pages[index]!;
    const candidate = right.pages[index]!;
    const expectedRatio = expected.width / expected.height;
    const candidateRatio = candidate.width / candidate.height;
    if (Math.abs(expectedRatio - candidateRatio) / expectedRatio < 0.015) identical += 1;
  }
  return identical / Math.max(left.pages.length, right.pages.length);
}

function matchLabelRuns(
  line: StructuredTextLine,
  actual: readonly StructuredTextLine[],
  remaining: ReadonlySet<number>,
  labelIndices: readonly number[],
): number[] {
  if (labelIndices.length < 2) return [];
  const runs = line.runs?.filter((run) => semanticText(run.text) !== "") ?? [];
  if (runs.length < 2) return [];
  const matches = new Set<number>();
  for (let index = 0; index < runs.length; index++) {
    const run = runs[index]!;
    let text = run.text;
    const next = runs[index + 1];
    if (next && /^[•\u26AB]$/.test(semanticText(text))) {
      text = `${text} ${next.text}`;
      index++;
    }
    let bestIndex: number | undefined;
    let bestDistance = Number.POSITIVE_INFINITY;
    for (const labelIndex of labelIndices) {
      if (!remaining.has(labelIndex) || matches.has(labelIndex)) continue;
      const label = actual[labelIndex]!;
      if (!equivalentText(text, label.text)) continue;
      const left = Math.abs(run.left - label.left);
      const top = Math.abs(line.top - label.top);
      if (left > POSITION_TOLERANCE || top > POSITION_TOLERANCE) continue;
      const distance = left * left + top * top;
      if (distance >= bestDistance) continue;
      bestIndex = labelIndex;
      bestDistance = distance;
    }
    if (bestIndex === undefined) return [];
    matches.add(bestIndex);
  }
  return [...matches];
}

function matchLines(
  expected: readonly StructuredTextLine[],
  actual: readonly StructuredTextLine[],
): number {
  const remaining = new Set(actual.map((_, index) => index));
  const labelIndices = [...remaining].filter((index) => actual[index]?.source === "label");
  let matched = 0;
  for (const line of expected) {
    let bestIndex: number | undefined;
    let bestDistance = Number.POSITIVE_INFINITY;
    remaining.forEach((index) => {
      const candidate = actual[index]!;
      if (!equivalentText(line.text, candidate.text)) return;
      const leftDelta = Math.abs(line.left - candidate.left);
      const topDelta = Math.abs(line.top - candidate.top);
      const candidateIsBulletMarker =
        candidate.marker &&
        (candidate.markerKind ??
          (/^(page|column) break$/.test(candidate.text) ? "break" : "bullet")) === "bullet";
      const leftTolerance =
        isBulletPrefixProjection(line.text) || candidateIsBulletMarker
          ? POSITION_TOLERANCE + BULLET_PREFIX_TOLERANCE
          : POSITION_TOLERANCE;
      if (leftDelta > leftTolerance || topDelta > POSITION_TOLERANCE) return;
      const distance = leftDelta * leftDelta + topDelta * topDelta;
      if (distance < bestDistance) {
        bestDistance = distance;
        bestIndex = index;
      }
    });
    const indices =
      bestIndex === undefined ? matchLabelRuns(line, actual, remaining, labelIndices) : [bestIndex];
    if (indices.length === 0) continue;
    for (const index of indices) remaining.delete(index);
    matched += 1;
  }
  return matched;
}

export function compareStructuredPdf(
  expected: StructuredPdf,
  actual: StructuredPdf,
): DocumentComparison {
  const pageCount = expected.pageCount === actual.pageCount;
  const geometryRatio = pageRatio(expected, actual);
  let matchedLines = 0;
  let expectedLines = 0;
  const expectedTextLines = comparableLines(expected.lines);
  const actualLines = comparableLines(actual.lines);
  const actualByPage = new Map<number, StructuredTextLine[]>();
  for (const line of actualLines) {
    const lines = actualByPage.get(line.page) ?? [];
    lines.push(line);
    actualByPage.set(line.page, lines);
  }
  for (let page = 1; page <= expected.pageCount; page += 1) {
    const lines = expectedTextLines.filter((line) => line.page === page);
    expectedLines += lines.length;
    matchedLines += matchLines(lines, actualByPage.get(page) ?? []);
  }
  const textRatio = expectedLines === 0 ? 1 : matchedLines / expectedLines;
  const expectedGraphics = expected.graphics ?? [];
  const actualGraphics = actual.graphics ?? [];
  const graphicsMatched = matchGraphics(expectedGraphics, actualGraphics);
  const graphicsRatio =
    expectedGraphics.length === 0 ? 1 : graphicsMatched / expectedGraphics.length;
  const score = pageCount
    ? geometryRatio * 0.15 + textRatio * 0.7 + graphicsRatio * 0.15
    : Math.min(textRatio, 0.8);
  const failures: string[] = [];
  if (!pageCount) {
    failures.push(`page count ${expected.pageCount} != ${actual.pageCount}`);
  }
  if (geometryRatio < DOCUMENT_PASS_RATIO) {
    failures.push(`page geometry ratio ${geometryRatio.toFixed(3)} < ${DOCUMENT_PASS_RATIO}`);
  }
  if (textRatio < DOCUMENT_PASS_RATIO) {
    failures.push(
      `structured text ratio ${textRatio.toFixed(3)} < ${DOCUMENT_PASS_RATIO} (${matchedLines}/${expectedLines})`,
    );
  }
  if (expectedGraphics.length > 0 && graphicsRatio < DOCUMENT_PASS_RATIO) {
    failures.push(
      `graphics alignment ratio ${graphicsRatio.toFixed(3)} < ${DOCUMENT_PASS_RATIO} (${graphicsMatched}/${expectedGraphics.length})`,
    );
  }
  return {
    score,
    pageCount,
    pageGeometryRatio: geometryRatio,
    graphicsRatio,
    expectedLines,
    actualLines: actualLines.length,
    matchedLines,
    failures,
  };
}

const GRAPHICS_POSITION_TOLERANCE = 0.05;

function matchGraphics(expected: readonly GraphicsItem[], actual: readonly GraphicsItem[]): number {
  const remaining = new Set(actual.keys());
  let matched = 0;
  for (const item of expected) {
    let closest: number | undefined;
    let bestDistance = Number.POSITIVE_INFINITY;
    for (const index of remaining) {
      const candidate = actual[index]!;
      if (candidate.page !== item.page || candidate.kind !== item.kind) continue;
      const left = Math.abs(candidate.left - item.left);
      const top = Math.abs(candidate.top - item.top);
      const width = Math.abs(candidate.width - item.width);
      const height = Math.abs(candidate.height - item.height);
      if (Math.max(left, top, width, height) >= GRAPHICS_POSITION_TOLERANCE) continue;
      const distance = left + top + width + height;
      if (distance >= bestDistance) continue;
      closest = index;
      bestDistance = distance;
    }
    if (closest === undefined) continue;
    remaining.delete(closest);
    matched++;
  }
  return matched;
}

export function reviewOraclePair(
  word: StructuredPdf,
  wps: StructuredPdf,
  projection: StructuredPdf,
): OracleReview {
  const oracleAgreement = compareStructuredPdf(word, wps).score;
  const wordComparison = compareStructuredPdf(word, projection);
  const wpsComparison = compareStructuredPdf(wps, projection);
  const wordVote = wordComparison.failures.length === 0;
  const wpsVote = wpsComparison.failures.length === 0;
  const hasConsensus = oracleAgreement >= ORACLE_CONSENSUS_RATIO;
  const decision = hasConsensus
    ? wordVote && wpsVote
      ? "pass"
      : "fail"
    : wordVote || wpsVote
      ? "oracle-split"
      : "fail";
  return {
    decision,
    oracleAgreement,
    wordVote,
    wpsVote,
    word: wordComparison,
    wps: wpsComparison,
  };
}
