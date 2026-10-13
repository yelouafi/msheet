import {PackedCellCodec} from "../internal/packed-cell-codec";
import {renameSheetRefsInFormula} from "@msheet/formula-language";
import {rewriteConditionalFormatConditionFormulas} from "@msheet/core/conditional-format-formulas";
import {rewriteDataValidationConditionFormulas} from "@msheet/data-validation";
import type {ConditionalFormatCondition, DataValidationCondition} from "@msheet/core/types";
import {readRangeCopySource, readRangeCopySourceOrigin, registerRangeCopySource, type WorkbookRangeCopySource} from "../range-copy-source";
import type {WorksheetCopyOrigins} from "../internal/worksheet-copy-origins";
import type {AuthoredCell} from "../model/workbook";
import type {RuleFormulaBindingSlot} from "../model/rule-formula-binding";
import type {CalculationBudget} from "../model/calculation-limits";
import {CellEditor, storedCells} from "../internal/cell-store";
import {ownData, type Immutable} from "../internal/owned-data";
import {detachData} from "../internal/detach-data";
import {renameStructuralFormulaBindings} from "./structural-formula-bindings";
import {projectConditionalFormatSlots} from "./project-conditional-format-slots";
import {projectValidationSlots} from "./project-validation-formula-labels";

/** Reconcile only the captured worksheet's proven local lineage. Qualified
 * references in foreign or detached/imported data retain their authored names.
 * Historical rule programs receive an ordered rename, never a flattened label. */
export function resolveCapturedRangeOrigin(token: WorkbookRangeCopySource, sheets: Readonly<Record<string, {readonly name: string}>>,
  origins: WorksheetCopyOrigins | undefined, budget: CalculationBudget): WorkbookRangeCopySource {
  const captured = readRangeCopySource(token), origin = readRangeCopySourceOrigin(token), sheet = captured.sheet;
  if (!origin || origins?.get(sheet.id) !== origin || !Object.hasOwn(sheets, sheet.id)) return token;
  const name = sheets[sheet.id].name;
  if (name === sheet.name) return token;
  const rename = (formula: string) => {
    budget.charge("maxExpressionSteps", formula.length + sheet.name.length + name.length);
    return renameSheetRefsInFormula(formula, sheet.name, name, {decimalSeparator: "."});
  };
  const cells = new CellEditor<AuthoredCell>(sheet.cells, new PackedCellCodec<AuthoredCell>());
  for (const [row, col, cell] of storedCells<AuthoredCell>(sheet.cells)) {
    budget.charge("maxCellReads", 1);
    if (cell.content.kind !== "formula") continue;
    const formula = rename(cell.content.formula);
    if (formula !== cell.content.formula) {budget.charge("maxMaterializedCells", 1); cells.set(row, col, {...cell, content: {kind: "formula", formula}});}
  }
  const slots = (current: readonly Immutable<RuleFormulaBindingSlot>[]) => current.map(slot => {
    budget.charge("maxMaterializedCells", 1);
    return {...slot, bindings: renameStructuralFormulaBindings(slot.bindings, sheet.id, sheet.name, name, budget)};
  });
  const conditionalFormats = sheet.conditionalFormats?.map(rule => {
    budget.charge("maxMaterializedCells", 1);
    if (rule.scope || rule.pivotFormulas) throw new TypeError("Captured cell ranges cannot own Pivot-scoped formula programs.");
    if (!rule.formulaBindings) return {...rule, condition: rewriteConditionalFormatConditionFormulas(detachData<ConditionalFormatCondition>(rule.condition), rename)};
    const projected = projectConditionalFormatSlots(rule.condition, slots(rule.formulaBindings), slot => rename(slot.formula), budget);
    return {...rule, condition: projected.condition, formulaBindings: projected.slots};
  });
  const dataValidationRules = sheet.dataValidationRules?.map(rule => {
    budget.charge("maxMaterializedCells", 1);
    return rule.formulaBindings ? {...rule, ...projectValidationSlots(rule.condition, slots(rule.formulaBindings), slot => rename(slot.formula), budget)}
      : {...rule, condition: rewriteDataValidationConditionFormulas(detachData<DataValidationCondition>(rule.condition), rename)};
  });
  return registerRangeCopySource(ownData({...captured, sheet: {...sheet, name, cells: cells.finish().cells,
    ...(conditionalFormats ? {conditionalFormats} : {}), ...(dataValidationRules ? {dataValidationRules} : {})}}), origin);
}
