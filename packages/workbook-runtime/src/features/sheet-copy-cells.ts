import {PackedCellCodec} from "../internal/packed-cell-codec";
import { CellEditor, storedCells, type CellStore } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { validateSheetCopyBindingOwners, type SheetCopyBindingOwners } from "./sheet-copy-bindings";
import { rewriteSheetCopyFormula } from "./sheet-copy-formula";

/** The immutable sparse tree may share unchanged records with the source. Only
 * authored content is copied here; compiled programs and calculated output have
 * their own owner/candidate lifecycle. No vacant rectangle is materialized. */
export function copySheetCells(cells: CellStore<AuthoredCell>, owners: SheetCopyBindingOwners,
  budget: CalculationBudget): CellStore<AuthoredCell> {
  validateSheetCopyBindingOwners(owners, budget);
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  const names = {sheets: [{from: owners.source.name, to: owners.target.name}], tables: owners.tables};
  for (const [row, col, cell] of storedCells(cells)) {
    budget.charge("maxCellReads", 1);
    budget.charge("maxExpressionSteps", 1);
    const content = cell.content.kind === "formula"
      ? {...cell.content, formula: rewriteSheetCopyFormula(cell.content.formula, names, budget)} : cell.content;
    let hyperlink = cell.hyperlink;
    if (hyperlink?.kind === "namedRange" && hyperlink.scope?.kind === "worksheet" && hyperlink.scope.sheetId === owners.source.id)
      hyperlink = {...hyperlink, scope: {...hyperlink.scope, sheetId: owners.target.id}};
    if (hyperlink?.kind === "range" && hyperlink.sheetId === owners.source.id) {
      hyperlink = hyperlink.range !== undefined
        ? {...hyperlink, sheetId: owners.target.id, range: hyperlink.range.sheet?.toUpperCase() === owners.source.name.toUpperCase()
          ? {...hyperlink.range, sheet: owners.target.name} : hyperlink.range}
        : {...hyperlink, sheetId: owners.target.id};
    }
    if ((content.kind === "formula" && cell.content.kind === "formula" && content.formula !== cell.content.formula)
      || hyperlink !== cell.hyperlink) {
      budget.charge("maxMaterializedCells", 1);
      editor.set(row, col, {...cell, content, ...(hyperlink === undefined ? {} : {hyperlink})});
    }
  }
  return editor.finish().cells;
}
