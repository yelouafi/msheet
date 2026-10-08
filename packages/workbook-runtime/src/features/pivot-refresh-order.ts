import type {Immutable} from "../internal/owned-data";
import type {AuthoredPivot} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";

/** Workbook presentation order breaks ties between independent refreshes. */
export function orderPivotRefreshIds(reports: Readonly<Record<string, Immutable<Pick<AuthoredPivot, "sheetId" | "anchor">>>>, sheetOrder: readonly string[],
  ids: readonly string[], budget: CalculationBudget): string[] {
  budget.charge("maxMaterializedCells", sheetOrder.length + ids.length);
  const sheets = new Map(sheetOrder.map((id, index) => [id, index]));
  const result = [...new Set(ids)];
  return result.sort((left, right) => {
    budget.charge("maxExpressionSteps", left.length + right.length + 1);
    const a = Object.hasOwn(reports, left) ? reports[left] : undefined, b = Object.hasOwn(reports, right) ? reports[right] : undefined;
    if (!a || !b) return a ? -1 : b ? 1 : left.localeCompare(right);
    return (sheets.get(a.sheetId) ?? Number.MAX_SAFE_INTEGER) - (sheets.get(b.sheetId) ?? Number.MAX_SAFE_INTEGER)
      || a.anchor.row - b.anchor.row || a.anchor.col - b.anchor.col || left.localeCompare(right);
  });
}
