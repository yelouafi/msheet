import {validationFormulaBasis} from "./features/validation-formula-basis";
import type { RuleReferenceTransform } from "./model/rule-formula-binding";
import type {CellCoord} from "@msheet/core/types";
import { isCoordInBounds, normalizeBounds } from "@msheet/core/bounds";
import { invalidateTableColumnRefsInFormula, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { AuthoredWorkbook, AuthoredSheet } from "./model/workbook";
import { ownData, type Immutable } from "./internal/owned-data";
import { AxisSplice } from "./internal/axis-splice";
import { projectStructuralRange } from "./internal/structural-range";
import type { CalculationBudget } from "./model/calculation-limits";
import { prepareFormulaRewrite } from "./features/sheet-references";
import { collectRuleFormulas } from "./features/document-rule-formula-slots";
import { updateRuleFormulaSlots } from "./features/update-rule-formula-slots";
import {createTableRemovalRuleTransform} from "./features/table-removal-rule-transform";

export type TableReferenceRemoval = Immutable<Extract<RuleReferenceTransform, {kind: "invalidateTableColumns"}>["tables"][number]> & {readonly tableId: string};

/** Invalidate removed owners in ORIGINAL coordinates before any cells move.
 * Bind rule instances first so implicit references use each instance's table
 * membership, rather than one anchor's membership for an entire rule. */
export function prepareStructuralTableReferences(document: Immutable<AuthoredWorkbook>, sheetId: string,
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const removals: TableReferenceRemoval[] = [];
  for (const table of Object.values(document.tables)) {
    budget.charge("maxCellReads", 1);
    if (table.sheetId !== sheetId) continue;
    const entireTable = projectStructuralRange(table.range, axis, splice) === null;
    const bounds = normalizeBounds(table.range);
    const columns = table.columns.filter(column => {
      budget.charge("maxCellReads", 1);
      return entireTable || axis === "col" && splice.mapIndex(bounds.topLeft.col + column.index) === null;
    });
    if (columns.length) {
      budget.charge("maxMaterializedCells", columns.length + 1);
      removals.push({sheetId, tableId: table.id, tableName: table.name, range: table.range,
        columnNames: columns.map(column => column.name), entireTable});
    }
  }
  return prepareTableRemovalReferences(document, removals, budget, registry,
    (id, cell) => id !== sheetId || splice.mapIndex(cell[axis]) !== null);
}

/** One ordered reference invalidation for already-projected table owners. This
 * runs in original coordinates before either whole-axis or local relocation. */
export function prepareTableRemovalReferences(document: Immutable<AuthoredWorkbook>, removals: readonly TableReferenceRemoval[], budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView,
  ownerSurvives?: (sheetId: string, cell: CellCoord) => boolean) {
  if (!removals.length) return {document, changes: {}};
  const sheets: Record<string, Immutable<AuthoredSheet>> = Object.create(null);
  for (const sheet of Object.values(document.sheets)) {
    const host = {id: sheet.id, name: sheet.name};
    const conditionalFormats = sheet.conditionalFormats?.map(rule => {
      if (rule.formulaBindings || rule.scope) return rule;
      const formulas = collectRuleFormulas({family: "conditionalFormat", value: rule.condition}, budget);
      const anchor = rule.formulaAnchor ?? normalizeBounds(rule.ranges[0]).topLeft;
      const formulaBindings = updateRuleFormulaSlots([], formulas, host, anchor, rule.ranges, budget);
      return formulaBindings ? {...rule, formulaAnchor: anchor, formulaBindings} : rule;
    });
    const dataValidationRules = sheet.dataValidationRules?.map(rule => {
      if (rule.formulaBindings) return rule;
      const formulas = collectRuleFormulas({family: "validation", value: rule.condition}, budget);
      const anchor = validationFormulaBasis(rule.condition).anchor
        ?? normalizeBounds(rule.ranges[0]).topLeft;
      const formulaBindings = updateRuleFormulaSlots([], formulas, host, anchor, rule.ranges, budget);
      return formulaBindings ? {...rule, formulaBindings} : rule;
    });
    budget.charge("maxMaterializedCells", 1 + (conditionalFormats?.length ?? 0) + (dataValidationRules?.length ?? 0));
    sheets[sheet.id] = ownData({...sheet, ...(conditionalFormats ? {conditionalFormats} : {}), ...(dataValidationRules ? {dataValidationRules} : {})});
  }
  const rewritten = prepareFormulaRewrite({sheets, tables: document.tables, names: document.namedRanges,
    programs: {}, cellTraversal: "structured", budget,
    ruleBindingTransform: createTableRemovalRuleTransform(document.tables, removals, budget, registry, ownerSurvives),
    bindingTransform: {kind: "invalidateTableColumns", tables: removals.map(({tableId: _id, ...descriptor}) => descriptor)},
    rewrite: (formula, owner) => {
      for (const removal of removals) {
        budget.charge("maxExpressionSteps", formula.length);
        formula = invalidateTableColumnRefsInFormula(formula, {tableName: removal.tableName,
          columnNames: removal.columnNames, invalidateEntireTable: removal.entireTable,
          includeImplicit: owner.tableId === removal.tableId || owner.sheetId === removal.sheetId
            && owner.cell !== undefined && isCoordInBounds(normalizeBounds(removal.range), owner.cell)});
      }
      return formula;
    }});
  return {document: ownData({...document, sheets: rewritten.sheets, tables: rewritten.tables, namedRanges: rewritten.names}), changes: rewritten.changes};
}
