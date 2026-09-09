import {getStructuredReferenceOccurrences, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {CellCoord} from "@msheet/core/types";
import type {AuthoredTable} from "../model/workbook";
import type {RuleFormulaBindingSlot, RuleReferenceTransform} from "../model/rule-formula-binding";
import type {CalculationBudget} from "../model/calculation-limits";
import type {TableReferenceRemoval} from "../prepare-structural-table-references";
import {ownData, type Immutable} from "../internal/owned-data";
import {readStructuralFormulaBinding} from "./structural-formula-bindings";

/** A shared implicit reference invalidated in one table must also retain an
 * already-missing column in its other table contexts. Otherwise its #REF! label
 * hides a binding that can revive when that missing column is later created.
 * Unaffected slots and valid columns in other contexts remain dynamic. */
export function createTableRemovalRuleTransform(tables: Readonly<Record<string, Immutable<AuthoredTable>>>,
  removals: readonly TableReferenceRemoval[], budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView,
  ownerSurvives?: (sheetId: string, cell: CellCoord) => boolean) {
  budget.charge("maxMaterializedCells", removals.length);
  const base = ownData<Extract<RuleReferenceTransform, {kind: "invalidateTableColumns"}>>({kind: "invalidateTableColumns",
    tables: removals.map(({tableId: _id, ...table}) => table)});
  return (slot: Immutable<RuleFormulaBindingSlot>, sheetId: string): typeof base => {
    const affected = new Map<string, string>();
    for (const binding of slot.bindings) for (const removal of removals) {
      budget.charge("maxCellReads", 1);
      if (removal.sheetId !== sheetId) continue;
      const start = {row: Math.max(binding.range.start.row, removal.range.start.row), col: Math.max(binding.range.start.col, removal.range.start.col)};
      const end = {row: Math.min(binding.range.end.row, removal.range.end.row), col: Math.min(binding.range.end.col, removal.range.end.col)};
      if (start.row > end.row || start.col > end.col) continue;
      // A rectangular deletion contains this whole intersection iff it contains
      // all four corners. Only a surviving owner can invalidate a shared slot.
      budget.charge("maxMaterializedCells", 4);
      const point = [start, end, {row: start.row, col: end.col}, {row: end.row, col: start.col}].find(cell => {
        budget.charge("maxCellReads", 1); return !ownerSurvives || ownerSurvives(sheetId, cell);
      });
      if (!point) continue;
      const formula = readStructuralFormulaBinding(binding, point, budget, registry);
      budget.charge("maxExpressionSteps", formula.length);
      budget.charge("maxMaterializedCells", removal.columnNames.length);
      const removed = new Set(removal.columnNames.map(name => {budget.charge("maxExpressionSteps", name.length); return name.toUpperCase();}));
      for (const occurrence of getStructuredReferenceOccurrences(formula)) {
        budget.charge("maxMaterializedCells", 1);
        if (occurrence.mode !== "implicit") continue;
        for (const name of occurrence.reference.columns) {
          budget.charge("maxExpressionSteps", name.length);
          const key = name.toUpperCase();
          if ((removal.entireTable || removed.has(key)) && !affected.has(key)) {
            budget.charge("maxMaterializedCells", 1); affected.set(key, name);
          }
        }
      }
    }
    if (!affected.size) return base;
    const extra: (typeof base.tables)[number][] = [];
    budget.charge("maxMaterializedCells", slot.bindings.length);
    let outside = slot.bindings.map(binding => binding.range);
    for (const id in tables) {
      const table = tables[id];
      budget.charge("maxCellReads", 1);
      if (table.sheetId !== sheetId || !slot.bindings.some(binding => {
        budget.charge("maxCellReads", 1);
        return binding.range.start.row <= table.range.end.row && binding.range.end.row >= table.range.start.row
          && binding.range.start.col <= table.range.end.col && binding.range.end.col >= table.range.start.col;
      })) continue;
      const next: typeof outside = [];
      for (const piece of outside) {
        budget.charge("maxCellReads", 1);
        const top = Math.max(piece.start.row, table.range.start.row), bottom = Math.min(piece.end.row, table.range.end.row);
        const left = Math.max(piece.start.col, table.range.start.col), right = Math.min(piece.end.col, table.range.end.col);
        if (top > bottom || left > right) {budget.charge("maxMaterializedCells", 1); next.push(piece); continue;}
        const emit = (r1: number, c1: number, r2: number, c2: number) => {
          if (r1 > r2 || c1 > c2) return;
          budget.charge("maxMaterializedCells", 1); next.push({start: {row: r1, col: c1}, end: {row: r2, col: c2}});
        };
        emit(piece.start.row, piece.start.col, top - 1, piece.end.col);
        emit(bottom + 1, piece.start.col, piece.end.row, piece.end.col);
        emit(top, piece.start.col, bottom, left - 1);
        emit(top, right + 1, bottom, piece.end.col);
      }
      outside = next;
      budget.charge("maxMaterializedCells", table.columns.length);
      const names = new Set(table.columns.map(column => {budget.charge("maxExpressionSteps", column.name.length); return column.name.toUpperCase();}));
      const missing: string[] = [];
      for (const [key, name] of affected) {budget.charge("maxCellReads", 1); if (!names.has(key)) missing.push(name);}
      if (!missing.length) continue;
      budget.charge("maxMaterializedCells", missing.length + 1);
      extra.push({sheetId, tableName: table.name, range: table.range, columnNames: missing, entireTable: false});
    }
    if (!extra.length && !outside.length) return base;
    budget.charge("maxMaterializedCells", base.tables.length + extra.length + outside.length + affected.size);
    const columnNames = ownData([...affected.values()]);
    return ownData({kind: "invalidateTableColumns", tables: [...base.tables, ...extra],
      ...(outside.length ? {implicitRanges: outside.map(range => ({sheetId, range, columnNames}))} : {})});
  };
}
