import {captureEvaluationClock} from "@msheet/core/temporal";
import type {WorksheetCopyOrigins} from "./internal/worksheet-copy-origins";
import {equalData} from "./internal/equal-data";
import type {WorkbookCommandEffects} from "./model/command-effects";
import type {WorkbookPreparationScheduler} from "./preparation-scheduler";
import type {PivotComputationExecutor} from "@msheet/pivot";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {WorkbookCommand} from "./commands";
import type {Immutable} from "./internal/owned-data";
import type {Version} from "./internal/version-store";
import type {BackgroundPreparation, Preparation} from "./internal/command-coordinator";
import {startPivotCalculationPlan} from "./internal/pivot-calculation-plan";
import {createPivotCalculationCache} from "./features/pivot-calculation-cache";
import {CalculationLimitError, createCommandBudget, type CalculationLimits} from "./model/calculation-limits";
import type {WorkbookState} from "./model/workbook";
import type {WorkbookCommandFeedback} from "./command-feedback";
import {historyExemptSheetFields} from "./model/document-sheet-fields";
import {planWorkbookCommand} from "./prepare-command";

type Result = Preparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects>;
type Pending = BackgroundPreparation<WorkbookState, WorkbookCommandFeedback, WorkbookCommandEffects>;

/** A captured command may restart after calculation-only publication. Authored
 * branches must retain their identities, including every worksheet's geometry,
 * names, settings and rules. Compare shared roots, never traverse cell storage.
 * Definition edits and slicer selections select unchanged report definitions/captures,
 * allowing independent authored edits. Definition edits may also follow automatic
 * value refreshes with unchanged source configuration and schema. Current placement, generated regions,
 * formulas and validation are always prepared again. */
export function prepareAuthoredCommandBackground(initialBase: Version<WorkbookState>,
  command: Immutable<WorkbookCommand>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, executor: PivotComputationExecutor | undefined, schedule?: WorkbookPreparationScheduler, copyOrigins?: WorksheetCopyOrigins): Result | Pending {
  const budget = createCommandBudget(limits), clock = captureEvaluationClock(new Date()), cache = createPivotCalculationCache();
  const document = initialBase.state.document;
  const cellInput = command.kind === "cells.write" || command.kind === "cells.edit" || command.kind === "cells.editMany";
  let structuralConflict = false;
  const sameCellInputBase = (base: Version<WorkbookState>) => {
    // Pivot lifecycle changes do not relocate authored cell inputs. Revalidate
    // the command against current reports, sources and generated regions while
    // retaining the original worksheet/semantic preconditions.
    for (const key of Object.keys(document) as (keyof typeof document)[]) {
      budget.charge("maxCellReads", 1);
      if (key !== "sheets" && key !== "pivotTables" && key !== "pivotSources" && key !== "sheetObjects"
        && document[key] !== base.state.document[key]) return false;
    }
    for (const id of document.sheetOrder) {
      const before = document.sheets[id], after = base.state.document.sheets[id];
      if (!after || after.gridRows < before.gridRows || after.gridCols < before.gridCols) return false;
      for (const key of new Set([...Object.keys(before), ...Object.keys(after)]) as Set<keyof typeof before>) {
        budget.charge("maxCellReads", 1);
        if (key !== "gridRows" && key !== "gridCols" && !historyExemptSheetFields.some(field => field === key) && before[key] !== after[key]) return false;
      }
    }
    return true;
  };
  const sameDefinitionOwners = (base: Version<WorkbookState>) => {
    if (base.state.document.settings.locale !== document.settings.locale) return false;
    let ids: readonly string[];
    if (command.kind === "pivot.setDefinitions") ids = command.updates.map(update => update.pivotId);
    else if (command.kind === "slicer.setSelection") {
      const before = document.sheetObjects[command.objectId], after = base.state.document.sheetObjects[command.objectId];
      if (before?.kind !== "slicer" || after?.kind !== "slicer" || before.slicer.sourceId !== after.slicer.sourceId
        || before.slicer.fieldId !== after.slicer.fieldId || before.slicer.pivotTableIds !== after.slicer.pivotTableIds
        || before.slicer.selectedMemberKeys !== after.slicer.selectedMemberKeys) return false;
      ids = before.slicer.pivotTableIds;
    } else return false;
    // This is called only after a validated plan yielded computation. Preserve
    // owner preconditions, not a whole stale candidate or live worksheet input.
    for (const pivotId of ids) {
      budget.charge("maxCellReads", 1);
      const previous = document.pivotTables[pivotId], current = base.state.document.pivotTables[pivotId];
      const before = initialBase.state.calculation.pivots[pivotId], after = base.state.calculation.pivots[pivotId];
      if (!previous || !current || !before || !after || current.sourceId !== previous.sourceId
        || current.definition !== previous.definition) return false;
      if (after.resultRevision !== before.resultRevision || after.sourceSnapshot !== before.sourceSnapshot) {
        // An automatic value refresh does not invalidate a captured definition.
        // Recalculate it against the new capture, but never reinterpret fields
        // after schema/source changes or overwrite a competing definition edit.
        const oldSource = document.pivotSources[previous.sourceId], newSource = base.state.document.pivotSources[current.sourceId];
        if (command.kind !== "pivot.setDefinitions" || oldSource?.refreshPolicy !== "onSourceChange"
          || newSource?.refreshPolicy !== "onSourceChange" || after.sourceRevision <= before.sourceRevision
          || !equalData({...oldSource, revision: 0}, {...newSource, revision: 0})) return false;
        budget.charge("maxCellReads", before.sourceSnapshot.fields.length + after.sourceSnapshot.fields.length);
        if (!equalData(before.sourceSnapshot.fields, after.sourceSnapshot.fields)) return false;
      }
    }
    return true;
  };
  const sameAuthoredState = (base: Version<WorkbookState>) => {
    if (base.state.identities !== initialBase.state.identities) return false;
    for (const key of Object.keys(document) as (keyof typeof document)[]) {
      budget.charge("maxCellReads", 1);
      if (key !== "sheets" && document[key] !== base.state.document[key]) return false;
    }
    // sheetOrder identity above also proves the sheet identity set unchanged.
    for (const id of document.sheetOrder) {
      budget.charge("maxCellReads", 1);
      const before = document.sheets[id], after = base.state.document.sheets[id];
      if (!after) return false;
      if (before === after) continue;
      for (const key of new Set([...Object.keys(before), ...Object.keys(after)]) as Set<keyof typeof before>) {
        budget.charge("maxCellReads", 1);
        if (!historyExemptSheetFields.some(field => field === key) && before[key] !== after[key]) return false;
      }
    }
    return true;
  };
  const transfer = (item: Immutable<Exclude<WorkbookCommand, {kind: "workbook.batch"}>>, base: Version<WorkbookState>): Immutable<Exclude<WorkbookCommand, {kind: "workbook.batch"}>> => {
    budget.charge("maxExpressionSteps", 1);
    if (!item || typeof item !== "object") return item;
    if (item.kind === "pivot.refresh" && Array.isArray(item.pivotIds)) for (const id of item.pivotIds) {
      budget.charge("maxCellReads", 1);
      const owner = initialBase.state.document.pivotTables[id];
      if (owner && base.state.calculation.pivots[id]?.resultRevision !== initialBase.state.calculation.pivots[id]?.resultRevision)
        throw new StaleExpectation("The requested PivotTable was refreshed while this command was calculating.");
    }
    if ((item.kind !== "cells.write" && item.kind !== "cells.edit" && item.kind !== "cells.editMany") || item.expectedRevision === undefined) return item;
    // Later batch members may not have been validated before the first yield.
    // Never turn an originally stale/future expectation into a valid one.
    if (!Number.isSafeInteger(item.expectedRevision) || item.expectedRevision < 0)
      throw new StaleExpectation("Expected a nonnegative workbook revision.", "invalidRevision");
    if (item.expectedRevision !== initialBase.revision)
      throw new StaleExpectation("The workbook changed since this edit began.", "staleRevision");
    return {...item, expectedRevision: base.revision};
  };
  const prepare = (base: Version<WorkbookState>): Result | Pending => {
    try {
      if (structuralConflict) return {status: "rejected", code: "stale", message: "Worksheet coordinates changed while this edit was calculating."};
      if (base !== initialBase && !(command.kind === "pivot.setDefinitions" || command.kind === "slicer.setSelection"
        ? sameDefinitionOwners(base) : cellInput ? sameCellInputBase(base) : sameAuthoredState(base)))
        return {status: "rejected", code: "stale", message: "Authored workbook data changed while this command was calculating."};
      const currentCommand = base === initialBase ? command : command.kind === "workbook.batch"
        ? {...command, commands: command.commands.map(child => transfer(child, base))} : transfer(command, base);
      const plan = planWorkbookCommand(base, currentCommand, registry, limits, clock, budget, copyOrigins);
      let first = plan.next();
      while (!schedule && !first.done && first.value === undefined) first = plan.next();
      if (first.done) return first.value;
      return {status: "pending", ...startPivotCalculationPlan(plan, executor, first, cache, schedule), reprepare: prepare,
        ...(cellInput ? {restartOnPublication: (latest: Version<WorkbookState>, effects?: Immutable<WorkbookCommandEffects>) => {
          if (effects?.structure.length) {structuralConflict = true; return true;}
          if (latest.state.document.pivotTables !== base.state.document.pivotTables
            || latest.state.document.pivotSources !== base.state.document.pivotSources) return true;
          try {
            return Object.values(base.state.document.pivotTables).some(pivot => {
              budget.charge("maxCellReads", 1);
              return base.state.document.pivotSources[pivot.sourceId]?.refreshPolicy === "onSourceChange"
                && latest.state.calculation.pivots[pivot.id] !== base.state.calculation.pivots[pivot.id];
            });
          } catch (error) {
            // Re-preparation returns the exhausted budget as a typed rejection.
            if (error instanceof CalculationLimitError) return true;
            throw error;
          }
        }} : {})};
    } catch (error) {
      if (error instanceof StaleExpectation) return {status: "rejected", code: error.code, message: error.message};
      if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
      throw error;
    }
  };
  return prepare(initialBase);
}

class StaleExpectation extends Error {
  constructor(message: string, readonly code = "stale") {super(message);}
}
