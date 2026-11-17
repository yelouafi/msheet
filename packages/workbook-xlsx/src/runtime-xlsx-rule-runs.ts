import {validationFormulaBasis} from "@msheet/workbook-runtime";
import type {CellCoord, CellRange, ConditionalFormatRule, DataValidationRule} from "@msheet/core/types";
import {rewriteConditionalFormatConditionFormulas} from "@msheet/core/conditional-format-formulas";
import {getFormulaExpression, parse, translateFormulaReferences, relativeFormulaKey} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
import {CalculationLimitError, type CalculationBudget, type WorkbookSerializationReadModel} from "@msheet/workbook-runtime";

// Excel's validation-record ceiling bounds exported groups, not covered cells.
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
  rule: {id: string; ranges: CellRange[]}, family: "conditionalFormat" | "validation", budget: CalculationBudget): ExportRegion[] {
  const runs = snapshot.ruleFormulaRuns({sheetId, ruleId: rule.id, family, maxRuns: Number.MAX_SAFE_INTEGER});
  if (!runs) throw new TypeError("XLSX rule export requires formula runs.");
  type Group = ExportRegion & {members: ExportRegion[]};
  const buckets = new Map<string | symbol, Group[]>(), groups: Group[] = [];
  const at = (region: ExportRegion, anchor: CellCoord) => region.formulas.map(slot => {
    budget.charge("maxDependencyEdges", 1);
    budget.charge("maxExpressionSteps", slot.input.length);
    const input = translateFormulaReferences(slot.input, anchor.row - region.cell.row, anchor.col - region.cell.col);
    const restored = translateFormulaReferences(input, region.cell.row - anchor.row, region.cell.col - anchor.col);
    return restored.toUpperCase() === slot.input.toUpperCase() ? {...slot, input} : null;
  });
  for (const run of runs) {
    const region: ExportRegion = {ranges: [{start: {...run.range.start}, end: {...run.range.end}}], cell: {...run.range.start}, formulas: run.formulas.map(f => ({...f}))};
    for (const slot of region.formulas) budget.charge("maxExpressionSteps", slot.input.length);
    let key: string | symbol;
    try {
      key = JSON.stringify(region.formulas.map(slot => [slot.formula, relativeFormulaKey(slot.input, region.cell)]));
    } catch {
      // Key normalization uses the stricter structural rewriter. Accepted
      // formulas such as A1:INDEX(A:A,3) need no rewrite in their own run;
      // give them private buckets rather than risking a lossy merge.
      key = Symbol();
    }
    let bucket = buckets.get(key);
    if (!bucket) buckets.set(key, bucket = []);
    let merged = false;
    for (const group of bucket) {
      budget.charge("maxDependencyEdges", 1);
      const anchor = {row: Math.min(group.cell.row, region.cell.row), col: Math.min(group.cell.col, region.cell.col)};
      const left = at(group, anchor), right = at(region, anchor);
      const agrees = (slots: ReturnType<typeof at>) => slots.length === left.length && slots.every((slot, i) =>
        slot && left[i] && slot.formula === left[i]!.formula && slot.input === left[i]!.input);
      if (!agrees(right)) continue;
      // Existing members were proved at the current anchor. Recheck all of them
      // only when the bounding box moves, retaining their original run inputs.
      if ((anchor.row !== group.cell.row || anchor.col !== group.cell.col)
        && group.members.some(member => !agrees(at(member, anchor)))) continue;
      group.ranges.push(...region.ranges); group.members.push(region);
      group.cell = anchor; group.formulas = left as ExportRegion["formulas"];
      merged = true; break;
    }
    if (!merged) {
      if (groups.length >= MAX_RULE_INSTANCES) throw new CalculationLimitError("maxMaterializedCells");
      const group = {...region, ranges: [...region.ranges], members: [region]};
      bucket.push(group); groups.push(group);
    }
  }
  return groups;
}
/** These conditions evaluate each cell independently. Splitting an aggregate
 * rule (rank, average, color scale, data bar, icon set or duplicates) would
 * change its population and cannot use this export path. */
export function hasIndependentFormulaCondition(condition: {readonly type: ConditionalFormatRule["condition"]["type"]}): boolean {
  return condition.type === "formula" || condition.type === "cellValue" || condition.type === "text" || condition.type === "date";
}
export function exportBoundConditionalFormat(snapshot: WorkbookSerializationReadModel, sheetId: string, rule: ConditionalFormatRule, occupied: Set<string>, budget: CalculationBudget) {
  if (!hasIndependentFormulaCondition(rule.condition)) throw new TypeError("Expected an independent formula condition.");
  const regions = ruleExportRegions(snapshot, sheetId, rule, "conditionalFormat", budget);
  return regions.map(({cell, ranges, formulas}): ConditionalFormatRule => {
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
  defineListName: (formula: string) => string, budget: CalculationBudget) {
  const basis = validationFormulaBasis(rule.condition);
  if (!basis.anchored && rule.condition.kind !== "list") throw new TypeError("Expected an independent validation formula.");
  const regions = ruleExportRegions(snapshot, sheetId, rule, "validation", budget);
  // One equivalent reference program covers the original sqref union. Keep its
  // authored rectangles instead of exposing historical one-cell run fragments.
  if (rule.condition.kind === "list" && rule.condition.source.kind === "reference" && regions.length === 1)
    regions[0].ranges = rule.ranges;
  // Imported historical programs can contain more than the name-only programs
  // generated by list commands. Such expressions may require a relative base;
  // leave them on the explicit compatibility-warning path, without allocating
  // aliases whose A1 base would silently change their meaning.
  if (rule.condition.kind === "list" && rule.condition.source.kind === "namedRange" && regions.some(({formulas}) => formulas.length !== 1 || !isNamedListReference(formulas[0].input))) return null;
  return regions.map(({cell, ranges, formulas}): DataValidationRule => {
    if (rule.condition.kind === "list" && rule.condition.source.kind === "namedRange") {
      if (rule.condition.source.kind !== "namedRange" || formulas.length !== 1) throw new TypeError("Expected one named validation-list formula.");
      // Retain the reference expression, rather than freezing current dropdown
      // values or the range currently selected by its defined name.
      return {...rule, id: uniqueId(`${rule.id}-${cell.row}-${cell.col}`, occupied), ranges,
        condition: {kind: "list", source: {kind: "namedRange", name: defineListName(formulas[0].input)}}};
    }
    const condition = basis.rebuild(({formula}) => {
      const input = formulas.find(slot => slot.formula === formula)?.input;
      if (input === undefined) throw new TypeError("Missing validation formula slot.");
      return input;
    });
    const projectedBasis = validationFormulaBasis(condition);
    if (!projectedBasis.anchored) throw new TypeError("Unexpected validation kind.");
    return {...rule, id: uniqueId(`${rule.id}-${cell.row}-${cell.col}`, occupied), ranges,
      condition: structuredClone(projectedBasis.rebuild(undefined, {...cell})) as DataValidationRule["condition"]};
  });
}
