import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import { rewriteStructuralGeneratedFormulaReferences } from "./structural-generated-formula-references";
import { getSpreadsheetTableDataBodyBounds } from "@msheet/core/tables";
import { translateFormulaReferences } from "@msheet/formula-language";
import type { AuthoredTable } from "../model/workbook";
import type { AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { rewriteStructuralFormulaReferences } from "./structural-formula-references";

/** Project authored templates after geometry. Existing cell formulas are
 * transformed independently; the root must reconcile their override flags
 * against this new template before generating any newly admitted cells. */
export function prepareStructuralTableFormulas(previous: Immutable<AuthoredTable>, projected: Immutable<AuthoredTable>,
  host: {readonly id: string; readonly name: string}, target: {readonly id: string; readonly name: string},
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  if (previous.id !== projected.id || previous.sheetId !== host.id || projected.sheetId !== host.id)
    throw new TypeError("Structural table formula owners must agree.");
  budget.charge("maxMaterializedCells", previous.columns.length + projected.columns.length);
  const oldColumns = new Map(previous.columns.map(column => [column.id, column]));
  const oldBody = getSpreadsheetTableDataBodyBounds(previous), newBody = getSpreadsheetTableDataBodyBounds(projected);
  const rewrite = (formula: string) => generatedRegions?.length
    ? rewriteStructuralGeneratedFormulaReferences(formula, host.name, target.name, generatedRegions, axis, splice, budget)
    : rewriteStructuralFormulaReferences(formula, host.name, target.name, axis, splice, budget);
  const translate = (formula: string, offset: number) => {
    budget.charge("maxExpressionSteps", formula.length);
    return translateFormulaReferences(formula, offset, 0);
  };
  const columns = projected.columns.map(column => {
    const old = oldColumns.get(column.id);
    if (!old) return column;
    let calculatedFormula = old.calculatedFormula;
    if (calculatedFormula !== undefined) {
      // Pick the first surviving original body row. Rewriting a deleted anchor
      // can produce #REF even while later instances still have valid references.
      let source = oldBody?.topLeft.row;
      if (source !== undefined && host.id === target.id && axis === "row" && splice.kind === "delete"
        && source >= splice.index && source < splice.index + splice.count) source = splice.index + splice.count;
      if (oldBody && newBody && source !== undefined && source <= oldBody.bottomRight.row) {
        const destination = host.id === target.id && axis === "row" ? splice.mapIndex(source) : source;
        if (destination === null) throw new TypeError("Calculated-column donor was removed.");
        calculatedFormula = translate(rewrite(translate(calculatedFormula, source - oldBody.topLeft.row)), newBody.topLeft.row - destination);
      } else calculatedFormula = rewrite(calculatedFormula);
    }
    const total = old.total?.customFormula === undefined ? column.total : {...column.total!, customFormula: rewrite(old.total.customFormula)};
    const totalOverride = old.totalOverride?.kind !== "formula" ? column.totalOverride : {...old.totalOverride, formula: rewrite(old.totalOverride.formula)};
    const next = {...column, ...(calculatedFormula === undefined ? {} : {calculatedFormula}),
      ...(total === undefined ? {} : {total}), ...(totalOverride === undefined ? {} : {totalOverride})};
    return equalData(next, column) ? column : ownData(next);
  });
  return equalData(columns, projected.columns) ? projected : ownData({...projected, columns});
}
