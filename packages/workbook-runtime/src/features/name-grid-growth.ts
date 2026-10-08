import type { AuthoredName } from "../model/workbook";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { growNameCallerBindings } from "./name-caller-grid-growth";

type SheetGrid = {readonly gridRows: number; readonly gridCols: number};
/** Compose caller growth from authoritative before/after sheet dimensions.
 * Sheet creation and structural edits have separate ownership semantics. */
export function prepareNameGridGrowth(names: Readonly<Record<string, Immutable<AuthoredName>>>,
  previous: Readonly<Record<string, SheetGrid>>, next: Readonly<Record<string, SheetGrid>>, budget: CalculationBudget) {
  const grown = new Map<string, {before: SheetGrid; after: SheetGrid}>();
  for (const [id, before] of Object.entries(previous)) {
    const after = next[id];
    if (after && (after.gridRows > before.gridRows || after.gridCols > before.gridCols)) grown.set(id, {before, after});
  }
  if (!grown.size) return names;
  let result: Record<string, Immutable<AuthoredName>> | undefined;
  for (const [key, name] of Object.entries(names)) {
    budget.charge("maxCellReads", 1);
    if (!name.formulaBindings) continue;
    const seen = new Set<string>();
    const formulaBindings = name.formulaBindings.map(owner => {
      budget.charge("maxMaterializedCells", 1);
      if (seen.has(owner.callerSheetId)) throw new TypeError("Duplicate named-formula caller owner.");
      seen.add(owner.callerSheetId);
      const grid = grown.get(owner.callerSheetId);
      return grid ? growNameCallerBindings(owner, {rows: grid.before.gridRows, cols: grid.before.gridCols},
        {rows: grid.after.gridRows, cols: grid.after.gridCols}, budget) : owner;
    });
    for (const id of grown.keys()) if (!seen.has(id)) throw new TypeError("Missing named-formula caller owner.");
    result ??= {...names};
    result[key] = ownData({...name, formulaBindings});
  }
  return result ? ownData(result) : names;
}
