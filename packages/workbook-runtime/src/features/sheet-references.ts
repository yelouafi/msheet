import {PackedCellCodec} from "../internal/packed-cell-codec";
import { transformPivotFormulaReferences } from "./pivot-formula-program";
import {projectValidationSlots} from "./project-validation-formula-labels";
import { projectConditionalFormatSlots } from "./project-conditional-format-slots";
import { transformFormulaBindingReferences } from "./formula-binding-reference-transform";
import type { RuleReferenceTransform, RuleFormulaBindingSlot } from "../model/rule-formula-binding";
import type { CellCoord, ConditionalFormatCondition } from "@msheet/core/types";
import type { AuthoredName as NamedRange, AuthoredTable as SpreadsheetTable } from "../model/workbook";
import { rewriteConditionalFormatConditionFormulas } from "@msheet/core/conditional-format-formulas";
import { renameSheetRefsInFormula } from "@msheet/formula-language";
import { CellEditor, storedCells, type CellStore, type CellChange } from "../internal/cell-store";
import { detachData } from "../internal/detach-data";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredCell, AuthoredSheet } from "../model/workbook";
import type {StoredFormulaProgram} from "../internal/stored-program-root";
import type { CalculationBudget } from "../model/calculation-limits";
import {structuredFormulaCells} from "./structured-formula-cells";

export interface FormulaOwner {readonly sheetId?: string; readonly cell?: Immutable<CellCoord>; readonly tableId?: string; readonly definedName?: string}

/** Explicit formula-bearing stores only. Stable-ID references need no rewrite. */
type FormulaRewriteInput = {
  readonly budget?: CalculationBudget;
  readonly bindingTransform?: RuleReferenceTransform;
  readonly ruleBindingTransform?: (slot: Immutable<RuleFormulaBindingSlot>, sheetId: string) => Immutable<RuleReferenceTransform>;
  readonly rewrite: (formula: string, owner: FormulaOwner) => string;
  readonly additionalCells?: Readonly<Record<string, readonly CellCoord[]>>;
  /** Structural preparation may relocate formulas before calculation indexes
   * are rebuilt. In that case the authored store is the source of truth. */
  readonly cellTraversal?: "compiled" | "authored" | "structured";
  readonly sheets: Readonly<Record<string, Immutable<AuthoredSheet>>>;
  readonly programs: Readonly<Record<string, CellStore<StoredFormulaProgram>>>;
  readonly names: Readonly<Record<string, Immutable<NamedRange>>>;
  readonly tables: Readonly<Record<string, Immutable<SpreadsheetTable>>>;
};

export function prepareSheetReferenceRename(input: Omit<FormulaRewriteInput, "rewrite"> & { readonly oldName: string; readonly newName: string; readonly renamedSheetId?: string }) {
  return prepareFormulaRewrite({ ...input, ...(input.renamedSheetId === undefined ? {} : {bindingTransform: {kind: "renameSheet" as const, sheetId: input.renamedSheetId, oldName: input.oldName, newName: input.newName}}), rewrite: formula => renameSheetRefsInFormula(formula, input.oldName, input.newName, {decimalSeparator: "."}) });
}

export function prepareFormulaRewrite(input: FormulaRewriteInput) {
  const rewrite = input.rewrite;
  const rewriteBindings = (slots: readonly Immutable<RuleFormulaBindingSlot>[], sheetId?: string) => {
    if (!input.bindingTransform || !input.budget) throw new TypeError("Formula binding rewrite requires an explicit lifecycle transform.");
    const transform = input.bindingTransform, budget = input.budget;
    return slots.map(slot => {
      budget.charge("maxMaterializedCells", 1);
      const bindings = transformFormulaBindingReferences(slot.bindings,
        sheetId === undefined ? transform : input.ruleBindingTransform?.(slot, sheetId) ?? transform, budget);
      return {formula: slot.formula, bindings};
    });
  };
  const sheets = { ...input.sheets };
  const changes: Record<string, readonly CellChange<AuthoredCell>[]> = {};
  for (const [id, sheet] of Object.entries(sheets)) {
    const editor = new CellEditor<AuthoredCell>(sheet.cells, new PackedCellCodec<AuthoredCell>());
    const coordinates = new Map<string, CellCoord>();
    const addCoordinate = (row: number, col: number) => {
      const key = `${row}:${col}`;
      if (coordinates.has(key)) return;
      input.budget?.charge("maxMaterializedCells", 1);
      coordinates.set(key, {row, col});
    };
    if (input.cellTraversal === "structured") {
      for (const {row, col} of structuredFormulaCells(sheet.cells, input.budget)) addCoordinate(row, col);
    } else if (input.cellTraversal === "authored") {
      for (const [row, col, cell] of storedCells<AuthoredCell>(sheet.cells)) {
        input.budget?.charge("maxCellReads", 1);
        if (cell.content.kind === "formula") addCoordinate(row, col);
      }
    } else {
      for (const [row, col] of storedCells(input.programs[id] ?? null)) {
        input.budget?.charge("maxCellReads", 1);
        addCoordinate(row, col);
      }
    }
    for (const cell of input.additionalCells?.[id] ?? []) {
      input.budget?.charge("maxCellReads", 1);
      addCoordinate(cell.row, cell.col);
    }
    for (const {row, col} of coordinates.values()) {
      input.budget?.charge("maxCellReads", 1);
      const cell = editor.read(row, col);
      if (!cell.present || cell.value.content.kind !== "formula") continue;
      const formula = rewrite(cell.value.content.formula, {sheetId: id, cell: {row, col}});
      if (formula !== cell.value.content.formula) editor.set(row, col, { ...cell.value, content: { kind: "formula", formula } });
    }
    const edited = editor.finish();
    if (edited.changes.length) changes[id] = edited.changes;
    const dataValidationRules = sheet.dataValidationRules?.map(rule => {
      input.budget?.charge("maxMaterializedCells", 1);
      const condition = rule.condition;
      if (rule.formulaBindings) {
        const slots = rewriteBindings(rule.formulaBindings, id);
        if (condition.kind !== "number" && condition.kind !== "customFormula") return {...rule, formulaBindings: slots};
        return {...rule, ...projectValidationSlots(condition, slots,
          slot => rewrite(slot.formula, {sheetId: id, cell: condition.formulaAnchor ?? rule.ranges[0]?.start}), input.budget!)};
      }
      const owner = {sheetId: id, cell: (condition.kind === "customFormula" || condition.kind === "number" ? condition.formulaAnchor : undefined) ?? rule.ranges[0]?.start};
      if (condition.kind === "customFormula") return { ...rule, condition: { ...condition, formula: rewrite(condition.formula, owner) } };
      if (condition.kind !== "number") return rule;
      return { ...rule, condition: { ...condition,
        operand: condition.operand.kind === "formula" ? { ...condition.operand, formula: rewrite(condition.operand.formula, owner) } : condition.operand,
        ...(condition.operand2?.kind === "formula" ? { operand2: { ...condition.operand2, formula: rewrite(condition.operand2.formula, owner) } } : {}),
      } };
    });
    const conditionalFormats = sheet.conditionalFormats?.map(rule => {
      input.budget?.charge("maxMaterializedCells", 1);
      if (rule.pivotFormulas) {
        if (!input.bindingTransform || !input.budget) throw new TypeError("Pivot formula history requires an explicit reference transform and budget.");
        const transform = input.bindingTransform, budget = input.budget;
        const slots = rule.pivotFormulas.slots.map(slot => ({...slot,
          program: transformPivotFormulaReferences(slot.program, transform, budget)}));
        const projected = projectConditionalFormatSlots(rule.condition, slots,
          slot => rewrite(slot.formula, {sheetId: id, cell: rule.formulaAnchor}), budget);
        return {...rule, condition: projected.condition, pivotFormulas: {...rule.pivotFormulas, slots: projected.slots}};
      }
      if (rule.formulaBindings) {
        const slots = rewriteBindings(rule.formulaBindings, id);
        const projected = projectConditionalFormatSlots(rule.condition, slots,
          slot => rewrite(slot.formula, {sheetId: id, cell: rule.formulaAnchor ?? rule.ranges[0]?.start}), input.budget!);
        return {...rule, condition: projected.condition, formulaBindings: projected.slots};
      }
      return { ...rule, condition: rewriteConditionalFormatConditionFormulas(detachData<ConditionalFormatCondition>(rule.condition), formula => rewrite(formula, {sheetId: id, cell: rule.formulaAnchor ?? rule.ranges[0]?.start})) };
    });
    const candidate = { ...sheet, cells: edited.cells,
      ...(dataValidationRules ? { dataValidationRules } : {}), ...(conditionalFormats ? { conditionalFormats } : {}),
    };
    sheets[id] = edited.cells === sheet.cells && equalData(sheet.dataValidationRules, dataValidationRules)
      && equalData(sheet.conditionalFormats, conditionalFormats) ? sheet : ownData(candidate);
  }
  const names = Object.fromEntries(Object.entries(input.names).map(([key, name]) => {
    input.budget?.charge("maxMaterializedCells", 1);
    const refersTo = name.refersTo === undefined ? undefined : rewrite(name.refersTo, {
      ...(name.scope?.kind === "worksheet" ? {sheetId: name.scope.sheetId} : {}),
      cell: name.baseCell ?? name.start, definedName: key,
    });
    if (name.formulaBindings) {
      if (name.refersTo === undefined) throw new TypeError("Bindings require a formula-name owner.");
      if (!input.bindingTransform || !input.budget) throw new TypeError("Formula binding rewrite requires an explicit lifecycle transform.");
      const transform = input.bindingTransform;
      const owners = name.formulaBindings.filter(owner => transform?.kind !== "deleteSheet" || owner.callerSheetId !== transform.sheetId);
      const formulaBindings = owners.map(owner => ({callerSheetId: owner.callerSheetId,
        bindings: rewriteBindings([{formula: name.refersTo!, bindings: owner.bindings}])[0].bindings}));
      return [key, ownData({...name, refersTo, formulaBindings})];
    }
    return [key, refersTo === name.refersTo ? name : ownData({ ...name, refersTo })];
  }));
  const tables = Object.fromEntries(Object.entries(input.tables).map(([id, table]) => {
    input.budget?.charge("maxMaterializedCells", 1 + table.columns.length);
    const columns = table.columns.map(column => ({ ...column,
      ...(column.calculatedFormula === undefined ? {} : { calculatedFormula: rewrite(column.calculatedFormula, {tableId: id, sheetId: table.sheetId}) }),
      ...(column.total?.customFormula === undefined ? {} : { total: { ...column.total, customFormula: rewrite(column.total.customFormula, {tableId: id, sheetId: table.sheetId}) } }),
      ...(column.totalOverride?.kind !== "formula" ? {} : {totalOverride: {...column.totalOverride,
        formula: rewrite(column.totalOverride.formula, {tableId: id, sheetId: table.sheetId,
          cell: {row: table.range.end.row, col: table.range.start.col + column.index}})}}),
    }));
    return [id, equalData(columns, table.columns) ? table : ownData({ ...table, columns })];
  }));
  return { sheets, changes, names, tables };
}
