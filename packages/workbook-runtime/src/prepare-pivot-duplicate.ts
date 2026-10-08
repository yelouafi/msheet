import {runPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import {createPivotGeneratedRegion} from "@msheet/pivot";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {WorkbookCommand} from "./commands";
import type {Preparation} from "./internal/command-coordinator";
import {ownData, type Immutable} from "./internal/owned-data";
import type {WorkbookState, AuthoredConditionalFormatRule, CalculatedPivot} from "./model/workbook";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";
import {preparePivotName} from "./features/pivot-name";
import {preparePivotPlacement} from "./features/pivot-placement";
import {prepareNameGridGrowth} from "./features/name-grid-growth";
import {planCalculatedState} from "./prepare-calculated-state";
/** Copy the published report and its source capture; duplication is not a refresh. */
export function *planPivotDuplicate(candidate: Immutable<WorkbookState>, command: Immutable<Extract<WorkbookCommand, {kind: "pivot.duplicate"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, now: Date, budget: CalculationBudget): PivotCalculationPlan<Preparation<WorkbookState> & {readonly retainedPivots?: Readonly<Record<string, Immutable<CalculatedPivot>>>}> {
  const reject = (code: string, message: string) => ({status: "rejected" as const, code, message});
  const document = candidate.document;
  if (typeof command.pivotId !== "string" || !Object.hasOwn(document.pivotTables, command.pivotId)) return reject("missingPivot", "The PivotTable does not exist.");
  if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId)) return reject("missingDestinationSheet", "The destination worksheet does not exist.");
  if (!command.anchor || ![command.anchor.row, command.anchor.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER)) return reject("invalidPivotAnchor", "Expected a valid report anchor.");
  const original = document.pivotTables[command.pivotId], retained = candidate.calculation.pivots[command.pivotId];
  if (!retained) return reject("missingPivotResult", "The PivotTable has no retained result to duplicate.");
  const named = preparePivotName(command.name, Object.values(document.pivotTables).map(pivot => pivot.name)); if (named.status === "rejected") return named;
  const next = candidate.identities.nextPivot, id = `pivot-${next}`;
  if (!Number.isSafeInteger(next + 1)) return reject("identityLimit", "PivotTable identity space exhausted.");
  if (Object.hasOwn(document.pivotTables, id)) throw new Error("Pivot allocator invariant violated.");
  const source = document.pivotSources[original.sourceId];
  if (!source) return reject("missingPivotSource", "The Pivot source does not exist.");
  const sourceRegion = source.kind === "range" ? {id: source.id, sheetId: source.sheetId, range: source.range}
    : source.kind === "region" ? source.dataRange ? {id: source.id, sheetId: source.sheetId, range: source.dataRange} : null
    : document.tables[source.tableId] ?? null;
  const regions = Object.values(document.pivotTables).flatMap(pivot => {
    const layout = candidate.calculation.pivots[pivot.id]?.layout;
    return layout?.width && layout.height ? [{id: pivot.id, ...createPivotGeneratedRegion(pivot.sheetId, pivot.anchor, layout)}] : [];
  });
  const placed = preparePivotPlacement({pivotId: id, sheetId: command.sheetId, anchor: command.anchor, layout: retained.layout,
    sheet: document.sheets[command.sheetId], calculatedCells: candidate.calculation.cells[command.sheetId] ?? null,
    source: sourceRegion, tables: Object.values(document.tables), pivots: regions});
  if (placed.status === "rejected") return placed;
  const copyDefinition = (definition: typeof original.definition) => ({...definition, filters: definition.filters.map((filter, index) => {
    budget.charge("maxMaterializedCells", 1);
    // The copy keeps the current selection without inheriting another report's control ownership.
    return filter.kind === "slicerItems" ? {id: `${id}:filter:${index + 1}`, kind: "items" as const, fieldId: filter.fieldId, mode: filter.mode, items: filter.items} : {...filter, id: `${id}:filter:${index + 1}`};
  })});
  const pivot = {...original, id, name: named.name, sheetId: command.sheetId, anchor: command.anchor, definition: copyDefinition(original.definition)};
  const result = {...retained, definition: copyDefinition(retained.definition), definitionSnapshot: copyDefinition(retained.definitionSnapshot), resultRevision: 1};
  let nextRule = candidate.identities.nextRule;
  const copies: Immutable<AuthoredConditionalFormatRule>[] = [];
  for (const sheet of Object.values(document.sheets)) for (const rule of sheet.conditionalFormats ?? []) {
    budget.charge("maxDependencyEdges", 1);
    if (rule.scope?.pivotTableId !== original.id) continue;
    if (!Number.isSafeInteger(nextRule + 1)) return reject("identityLimit", "Conditional-format identity space exhausted.");
    const scope = {...rule.scope, pivotTableId: id};
    copies.push(ownData({...rule, id: `rule-${nextRule++}`, scope,
      ...(rule.pivotFormulas ? {pivotFormulas: {...rule.pivotFormulas, scope}} : {})}));
  }
  const target = document.sheets[command.sheetId], existingRules = target.conditionalFormats ?? [];
  const maxPriority = existingRules.reduce((max, rule) => Math.max(max, rule.priority), -1);
  const sheets = {...document.sheets, [target.id]: {...target, gridRows: Math.max(target.gridRows, placed.gridRows), gridCols: Math.max(target.gridCols, placed.gridCols),
    ...(copies.length ? {conditionalFormats: [...existingRules, ...copies.map((rule, index) => ({...rule, priority: maxPriority + index + 1}))]} : {})}};
  const namedRanges = prepareNameGridGrowth(document.namedRanges, document.sheets, sheets, budget);
  const prepared = (yield* planCalculatedState(ownData({...candidate, identities: {...candidate.identities, nextPivot: next + 1, nextRule},
    document: {...document, sheets, namedRanges, pivotTables: {...document.pivotTables, [id]: pivot}},
    calculation: {...candidate.calculation, pivots: {...candidate.calculation.pivots, [id]: result}}}), {}, registry, limits, now, budget, true,
    {pivotDataChanged: true, includeVolatile: false}));
  return prepared.status === "prepared" ? {...prepared, retainedPivots: {[id]: prepared.state.calculation.pivots[id]}} : prepared;
}

export function preparePivotDuplicate(...args: Parameters<typeof planPivotDuplicate>): Preparation<WorkbookState> & {readonly retainedPivots?: Readonly<Record<string, Immutable<CalculatedPivot>>>} {
  return runPivotCalculationPlan(planPivotDuplicate(...args));
}
