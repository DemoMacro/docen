import type { StructuredPdf, StructuredTextLine } from "./pdf";

export const ORACLE_CONSENSUS_RATIO = 0.95;
export const DOCUMENT_PASS_RATIO = 0.95;
export const POSITION_TOLERANCE = 0.03;

export interface DocumentComparison {
  score: number;
  pageCount: boolean;
  pageGeometryRatio: number;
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
      .replace(/\s+([.,;:!?)\]}”]+)$/, "$1")
      .replace(/\s+/g, " ")
      .trim()
      .toLowerCase()
  );
}

function equivalentText(left: string, right: string): boolean {
  if (normalizedText(left) === normalizedText(right)) return true;
  return left.replace(/\s+/g, "") === right.replace(/\s+/g, "");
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
      if (leftDelta > POSITION_TOLERANCE || topDelta > POSITION_TOLERANCE) return;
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
  const actualByPage = new Map<number, StructuredTextLine[]>();
  for (const line of actual.lines) {
    const lines = actualByPage.get(line.page) ?? [];
    lines.push(line);
    actualByPage.set(line.page, lines);
  }
  for (let page = 1; page <= expected.pageCount; page += 1) {
    const lines = expected.lines.filter((line) => line.page === page);
    expectedLines += lines.length;
    matchedLines += matchLines(lines, actualByPage.get(page) ?? []);
  }
  const textRatio = expectedLines === 0 ? 1 : matchedLines / expectedLines;
  const score = pageCount ? geometryRatio * 0.2 + textRatio * 0.8 : Math.min(textRatio, 0.8);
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
  return {
    score,
    pageCount,
    pageGeometryRatio: geometryRatio,
    expectedLines,
    actualLines: actual.lines.length,
    matchedLines,
    failures,
  };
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
