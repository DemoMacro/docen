import { FormulaParseError, tokenizeFormula } from "@office-open/formula";

export function canInsertFormulaReference(formula: string, start: number, end: number): boolean {
  if (!formula.startsWith("=") || start < 1) return false;
  const suffix = formula.slice(end).trimStart();
  if (suffix && !/^[),+\-*/^&=<>:%#]/.test(suffix)) return false;
  try {
    const tokens = tokenizeFormula(formula.slice(0, start));
    let quotedSheet = false;
    let brackets = 0;
    let braces = 0;
    for (const token of tokens) {
      if (token.kind === "string") continue;
      if (token.text === "'" && brackets === 0) quotedSheet = !quotedSheet;
      if (quotedSheet) continue;
      if (token.text === "[") brackets++;
      if (token.text === "]") brackets--;
      if (token.text === "{") braces++;
      if (token.text === "}") braces--;
    }
    if (quotedSheet || brackets !== 0 || braces !== 0) return false;
    const last = tokens.findLast((token) => token.kind !== "end" && token.kind !== "whitespace");
    return (
      last?.kind === "open-paren" ||
      last?.kind === "comma" ||
      (last?.kind === "operator" && /^[=+\-*/^&<>:@!]+$/.test(last.text))
    );
  } catch (error) {
    if (error instanceof FormulaParseError) return false;
    throw error;
  }
}
