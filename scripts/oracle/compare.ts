import type { StructuredPdf, StructuredTextLine } from "./pdf";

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

function matchLines(
  expected: readonly StructuredTextLine[],
  actual: readonly StructuredTextLine[],
): number {
  const remaining = new Set(actual.map((_, index) => index));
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
    if (bestIndex !== undefined) {
      remaining.delete(bestIndex);
      matched += 1;
    }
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

function matchGraphics(
  expected: readonly {
    page: number;
    kind: string;
    left: number;
    top: number;
    width: number;
    height: number;
  }[],
  actual: readonly {
    page: number;
    kind: string;
    left: number;
    top: number;
    width: number;
    height: number;
  }[],
): number {
  if (expected.length === 0) return 0;
  let matched = 0;
  for (const item of expected) {
    const found = actual.find(
      (candidate) =>
        candidate.page === item.page &&
        candidate.kind === item.kind &&
        Math.abs(candidate.left - item.left) < GRAPHICS_POSITION_TOLERANCE &&
        Math.abs(candidate.top - item.top) < GRAPHICS_POSITION_TOLERANCE &&
        Math.abs(candidate.width - item.width) < GRAPHICS_POSITION_TOLERANCE &&
        Math.abs(candidate.height - item.height) < GRAPHICS_POSITION_TOLERANCE,
    );
    if (found) matched += 1;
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
  const wordVote =
    wordComparison.pageCount &&
    wordComparison.pageGeometryRatio >= DOCUMENT_PASS_RATIO &&
    wordComparison.score >= DOCUMENT_PASS_RATIO;
  const wpsVote =
    wpsComparison.pageCount &&
    wpsComparison.pageGeometryRatio >= DOCUMENT_PASS_RATIO &&
    wpsComparison.score >= DOCUMENT_PASS_RATIO;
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
