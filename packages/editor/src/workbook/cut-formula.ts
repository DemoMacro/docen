import {
  formatReferenceArea,
  parseFormula,
  traverseFormula,
  type FormulaRangeEdge,
} from "@office-open/formula";

export interface CutArea {
  startRow: number;
  endRow: number;
  startColumn: number;
  endColumn: number;
  rowOffset: number;
  columnOffset: number;
}

function contains(area: CutArea, edge: FormulaRangeEdge): boolean {
  return (
    "row" in edge &&
    "column" in edge &&
    edge.row >= area.startRow &&
    edge.row <= area.endRow &&
    edge.column >= area.startColumn &&
    edge.column <= area.endColumn
  );
}

export function moveFormulaReferences(
  formula: string,
  formulaSheet: string,
  movedFormula: boolean,
  sourceSheet: string,
  targetSheet: string,
  target: { row: number; column: number },
  areas: readonly CutArea[],
): string {
  const replacements: { start: number; end: number; text: string }[] = [];
  traverseFormula(parseFormula(formula), (node) => {
    if (node.kind !== "reference" || !node.reference?.areas?.length) return;
    let changed = false;
    const references = node.reference.areas.map((reference) => {
      if (reference.workbook || (reference.toSheet && reference.fromSheet !== reference.toSheet))
        return reference;
      const originalSheet = reference.fromSheet ?? formulaSheet;
      if (originalSheet.toLowerCase() !== sourceSheet.toLowerCase()) return reference;
      const area = areas.find(
        (candidate) =>
          contains(candidate, reference.start) &&
          contains(candidate, reference.end ?? reference.start),
      );
      if (!area) {
        if (!(movedFormula && sourceSheet !== targetSheet && !reference.fromSheet))
          return reference;
        changed = true;
        return { ...reference, fromSheet: sourceSheet };
      }
      changed = true;
      const shift = (edge: FormulaRangeEdge): FormulaRangeEdge =>
        "row" in edge && "column" in edge
          ? {
              ...edge,
              row: edge.row + target.row + area.rowOffset - area.startRow,
              column: edge.column + target.column + area.columnOffset - area.startColumn,
            }
          : edge;
      const local = (movedFormula ? targetSheet : formulaSheet) === targetSheet;
      return {
        ...reference,
        fromSheet: local && !reference.fromSheet ? undefined : targetSheet,
        toSheet: undefined,
        start: shift(reference.start),
        end: reference.end && shift(reference.end),
      };
    });
    if (changed)
      replacements.push({
        start: node.start,
        end: node.end,
        text:
          (node.raw.match(/^\s*=?\s*/)?.[0] ?? "") +
          (node.reference.implicitIntersection ? "@" : "") +
          references.map((area) => formatReferenceArea(area)).join(",") +
          (node.reference.spill ? "#" : "") +
          node.raw.slice(node.raw.trimEnd().length),
      });
  });
  for (const change of replacements.reverse())
    formula = formula.slice(0, change.start) + change.text + formula.slice(change.end);
  return formula;
}
