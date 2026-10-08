import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { AuthoredSheet } from "../model/workbook";
import type { SheetCopyBindingOwners } from "./sheet-copy-bindings";
import { copySheetCells } from "./sheet-copy-cells";
import { copySheetConditionalFormatRule, copySheetValidationRule } from "./sheet-copy-rules";

/** Detached worksheet owner only. Root must also clone tables, names, objects,
 * Pivot owners and retained formula semantics before publishing this sheet. */
export function copyAuthoredSheet(sheet: Immutable<AuthoredSheet>, owners: SheetCopyBindingOwners,
  identities: {readonly rules: Readonly<Record<string, string>>; readonly outlines: Readonly<Record<string, string>>},
  budget: CalculationBudget): Immutable<AuthoredSheet> {
  if (sheet.id !== owners.source.id || sheet.name !== owners.source.name) throw new TypeError("Invalid copied worksheet owner.");
  const used = {rules: new Set<string>(), outlines: new Set<string>()};
  const id = (kind: keyof typeof used, previous: string) => {
    budget.charge("maxExpressionSteps", 1 + previous.length);
    const next = Object.hasOwn(identities[kind], previous) ? identities[kind][previous] : undefined;
    if (!next || next === previous || used[kind].has(next)) throw new TypeError("Invalid copied worksheet child identity.");
    budget.charge("maxMaterializedCells", 1);
    used[kind].add(next);
    return next;
  };
  const groups = (values: NonNullable<Immutable<AuthoredSheet>["rowGroups"]>) => values.map(group => ({...group, id: id("outlines", group.id)}));
  const filters = sheet.filters === undefined ? undefined : Object.fromEntries(Object.entries(sheet.filters).map(([key, filter]) => {
    budget.charge("maxExpressionSteps", 1);
    budget.charge("maxMaterializedCells", 1);
    return [key, filter.range.sheet?.toUpperCase() === owners.source.name.toUpperCase()
      ? {...filter, range: {...filter.range, sheet: owners.target.name}} : filter];
  }));
  budget.charge("maxMaterializedCells", 1);
  return ownData({...sheet, id: owners.target.id, name: owners.target.name, visibility: "visible",
    cells: copySheetCells(sheet.cells, owners, budget),
    ...(filters === undefined ? {} : {filters}),
    ...(sheet.rowGroups === undefined ? {} : {rowGroups: groups(sheet.rowGroups)}),
    ...(sheet.columnGroups === undefined ? {} : {columnGroups: groups(sheet.columnGroups)}),
    ...(sheet.dataValidationRules === undefined ? {} : {dataValidationRules: sheet.dataValidationRules.map(rule =>
      copySheetValidationRule(rule, id("rules", rule.id), owners, budget))}),
    ...(sheet.conditionalFormats === undefined ? {} : {conditionalFormats: sheet.conditionalFormats.map(rule =>
      copySheetConditionalFormatRule(rule, id("rules", rule.id), owners, budget))}),
    // Border order compares competing edges within a sheet. Preserve authored
    // precedence; the workbook cursor already exceeds every copied edge order.
  });
}
