import { preparePivotFilterOwnership } from "./features/pivot-filter-ownership";
import { PivotSourceResolutionError, PivotComputationError } from "@msheet/pivot";
import { preparePivotSourceDefinition } from "./features/pivot-source-definition";
import { preparePivotName } from "./features/pivot-name";
import { preparePivotDefinition } from "./features/pivot-definition";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { WorkbookCommand } from "./commands";
import type { Preparation } from "./internal/command-coordinator";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import type { PivotSource, WorkbookState } from "./model/workbook";
import { captureCandidatePivotSource } from "./prepare-pivot-refresh";
import { prepareSettledPivotRefresh } from "./prepare-settled-pivot-refresh";

export function preparePivotCreation(commandBase: Immutable<WorkbookState>, candidate: Immutable<WorkbookState>,
  command: Immutable<Extract<WorkbookCommand, {kind: "pivot.create"}>>, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, now: Date, budget: CalculationBudget): Preparation<WorkbookState> {
  const reject = (code: string, message: string) => ({status: "rejected" as const, code, message});
  const document = candidate.document;
  const named = preparePivotName(command.name, Object.values(document.pivotTables).map(pivot => pivot.name));
  if (named.status === "rejected") return named;
  const name = named.name;
  if (typeof command.sheetId !== "string" || !Object.hasOwn(document.sheets, command.sheetId)) return reject("missingDestinationSheet", "The destination sheet does not exist.");
  if (!command.anchor || ![command.anchor.row, command.anchor.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER)) return reject("invalidPivotAnchor", "The PivotTable requires a valid anchor.");
  const next = candidate.identities.nextPivot;
  if (!Number.isSafeInteger(next + 1)) return reject("identityLimit", "PivotTable identity space exhausted.");
  const id = `pivot-${next}`, sourceId = `pivot-source-${next}`;
  if (Object.hasOwn(document.pivotTables, id)) throw new Error("Pivot allocator invariant violated.");
  const input = command.source;
  if (!input || typeof input !== "object") return reject("invalidPivotSource", "Expected a Pivot source descriptor.");
  let source: Immutable<PivotSource>;
  try {
    if (input.kind === "existing") {
      if (typeof input.sourceId !== "string" || !Object.hasOwn(document.pivotSources, input.sourceId)) return reject("missingPivotSource", "The Pivot source does not exist.");
      source = document.pivotSources[input.sourceId];
    } else {
      if (Object.hasOwn(document.pivotSources, sourceId)) throw new Error("Pivot source allocator invariant violated.");
      const prepared = preparePivotSourceDefinition(sourceId, 1, input);
      if (prepared.status === "rejected") return prepared;
      source = prepared.source;
    }
    const withSource = ownData({...candidate, document: {...document, pivotSources: {...document.pivotSources, [source.id]: source}}});
    const captured = captureCandidatePivotSource(withSource, source.id, budget);
    const validated = preparePivotDefinition(captured.fields, command.definition);
    if (validated.status === "rejected") return validated;
    const owned = preparePivotFilterOwnership(validated.definition, [], budget);
    if (owned.status === "rejected") return owned;
    const definition = validated.definition;
    const prepared = ownData({...withSource, identities: {...candidate.identities, nextPivot: next + 1}, document: {...withSource.document,
      pivotTables: {...document.pivotTables, [id]: {id, name, sourceId: source.id, sheetId: command.sheetId, anchor: command.anchor, definition}},
    }});
    return prepareSettledPivotRefresh(commandBase, prepared, [id], registry, limits, now, budget);
  } catch (error) {
    if (error instanceof CalculationLimitError) return reject("calculationLimit", error.message);
    if (error instanceof PivotSourceResolutionError || error instanceof PivotComputationError) return reject(error.code, error.message);
    throw error;
  }
}
