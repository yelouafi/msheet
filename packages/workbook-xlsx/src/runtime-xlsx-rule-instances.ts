import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import {xlsxRuleFormulaAnchor} from "./xlsx-codec-shared";
import type {CellCoord, CellRange, ConditionalFormatRule, DataValidationRule} from "@msheet/core/types";
import {rewriteConditionalFormatConditionFormulas} from "@msheet/core/conditional-format-formulas";
import {rewriteDataValidationConditionFormulas} from "@msheet/data-validation";
import {getFormulaExpression, parse, translateFormulaReferences} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
import type {WorkbookSerializationReadModel} from "@msheet/workbook-runtime";

// Excel's validation-record ceiling also bounds this explicit-rule expansion.
const MAX_RULE_INSTANCES = 65_534;
function uniqueId(base: string, occupied: Set<string>): string {
  let id = base, suffix = 1;
  while (occupied.has(id)) id = `${base}-${suffix++}`;
  occupied.add(id); return id;
}
function isNamedListReference(input: string): boolean {
  const expression = getFormulaExpression(input);
  if (expression === null) return false;
  try {
    const node = parse(tokenize(expression, {decimalSeparator: "."}));
    return node.type === "name" || node.type === "error";
  } catch {return false;}
}
type ExportRegion = {ranges: CellRange[]; cell: CellCoord; formulas: {formula: string; input: string}[]};
function ruleExportRegions(snapshot: WorkbookSerializationReadModel, sheetId: string,
  rule: {id: string; ranges: CellRange[]}, family: "conditionalFormat" | "validation"): ExportRegion[] {
  // Keep the finite historical per-cell policy. Whole/edge canonical programs
  // must use the public run read model, never enumerate a worksheet axis.
  if (!rule.ranges.some(r => r.end.row === MAX_ROWS - 1 || r.end.col === MAX_COLS - 1)) {
    const instances = snapshot.ruleFormulaInstances({sheetId, ruleId: rule.id, family, maxCells: MAX_RULE_INSTANCES});
    if (!instances) throw new TypeError("Missing rule bindings.");
    return instances.map(({cell, formulas}) => ({cell: {...cell}, formulas: formulas.map(f => ({...f})), ranges: [{start: {...cell}, end: {...cell}}]}));
  }
  const runs = snapshot.ruleFormulaRuns({sheetId, ruleId: rule.id, family, maxRuns: MAX_RULE_INSTANCES});
  if (!runs) throw new TypeError("Whole/edge XLSX rule export requires canonical formula runs.");
  const groups: ExportRegion[] = [];
  const at = (region: ExportRegion, anchor: CellCoord) => region.formulas.map(slot => {
    const input = translateFormulaReferences(slot.input, anchor.row - region.cell.row, anchor.col - region.cell.col);
    const restored = translateFormulaReferences(input, region.cell.row - anchor.row, region.cell.col - anchor.col);
    return restored.toUpperCase() === slot.input.toUpperCase() ? {...slot, input} : null;
  });
  for (const run of runs) {
    const region: ExportRegion = {ranges: [{start: {...run.range.start}, end: {...run.range.end}}], cell: {...run.range.start}, formulas: run.formulas.map(f => ({...f}))};
    let merged = false;
    for (const group of groups) {
      const ranges = [...group.ranges, ...region.ranges], anchor = xlsxRuleFormulaAnchor(ranges)!;
      const left = at(group, anchor), right = at(region, anchor);
      if (left.length !== right.length || left.some((slot, i) => !slot || !right[i] || slot.formula !== right[i]!.formula || slot.input !== right[i]!.input)) continue;
      group.ranges = ranges; group.cell = anchor; group.formulas = left as ExportRegion["formulas"];
      merged = true; break;
    }
    if (!merged) groups.push(region);
  }
  return groups;
}
/** These conditions evaluate each cell independently. Splitting an aggregate
 * rule (rank, average, color scale, data bar, icon set or duplicates) would
 * change its population and cannot use this export path. */
export function hasIndependentFormulaCondition(condition: {readonly type: ConditionalFormatRule["condition"]["type"]}): boolean {
  return condition.type === "formula" || condition.type === "cellValue" || condition.type === "text" || condition.type === "date";
}
export function exportBoundConditionalFormat(snapshot: WorkbookSerializationReadModel, sheetId: string, rule: ConditionalFormatRule, occupied: Set<string>) {
  if (!hasIndependentFormulaCondition(rule.condition)) throw new TypeError("Expected an independent formula condition.");
  const instances = ruleExportRegions(snapshot, sheetId, rule, "conditionalFormat");
  return instances.map(({cell, ranges, formulas}): ConditionalFormatRule => {
    const condition = rewriteConditionalFormatConditionFormulas(rule.condition, formula => {
      const input = formulas.find(slot => slot.formula === formula)?.input;
      if (input === undefined) throw new TypeError("Missing conditional-format formula slot.");
      return input;
    });
    return {...rule, id: uniqueId(`${rule.id}-${cell.row}-${cell.col}`, occupied), ranges,
      formulaAnchor: {...cell}, condition};
  });
}
export function exportBoundValidation(snapshot: WorkbookSerializationReadModel, sheetId: string, rule: DataValidationRule, occupied: Set<string>,
  defineListName: (formula: string) => string) {
  if (rule.condition.kind !== "customFormula" && rule.condition.kind !== "number" && rule.condition.kind !== "list") throw new TypeError("Expected an independent validation formula.");
  const instances = ruleExportRegions(snapshot, sheetId, rule, "validation");
  // Imported historical programs can contain more than the name-only programs
  // generated by list commands. Such expressions may require a relative base;
  // leave them on the explicit compatibility-warning path, without allocating
  // aliases whose A1 base would silently change their meaning.
  if (rule.condition.kind === "list" && instances.some(({formulas}) => formulas.length !== 1 || !isNamedListReference(formulas[0].input))) return null;
  return instances.map(({cell, ranges, formulas}): DataValidationRule => {
    if (rule.condition.kind === "list") {
      if (rule.condition.source.kind !== "namedRange" || formulas.length !== 1) throw new TypeError("Expected one named validation-list formula.");
      // Retain the reference expression, rather than freezing current dropdown
      // values or the range currently selected by its defined name.
      return {...rule, id: uniqueId(`${rule.id}-${cell.row}-${cell.col}`, occupied), ranges,
        condition: {kind: "list", source: {kind: "namedRange", name: defineListName(formulas[0].input)}}};
    }
    const condition = rewriteDataValidationConditionFormulas(rule.condition, formula => {
      const input = formulas.find(slot => slot.formula === formula)?.input;
      if (input === undefined) throw new TypeError("Missing validation formula slot.");
      return input;
    });
    if (condition.kind !== "customFormula" && condition.kind !== "number") throw new TypeError("Unexpected validation kind.");
    return {...rule, id: uniqueId(`${rule.id}-${cell.row}-${cell.col}`, occupied), ranges,
      condition: {...condition, formulaAnchor: {...cell}}};
  });
}
