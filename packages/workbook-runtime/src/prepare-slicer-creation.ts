import type { SheetObject } from "./model/chart";
import { PivotSourceResolutionError } from "@msheet/pivot";
import { captureCandidatePivotSource } from "./prepare-pivot-refresh";
import { validateTimelineField } from "./features/slicer-timeline";
import type { WorkbookCommand } from "./commands";
import type { WorkbookState } from "./model/workbook";

import { ownData, type Immutable } from "./internal/owned-data";
import type { Preparation } from "./internal/command-coordinator";
import { CalculationLimitError, type CalculationBudget } from "./model/calculation-limits";
import { readDocumentRecord } from "./model/document-record";
import { decodeDocumentObjects } from "./decode-document-objects";

/** A new slicer starts with no selection/filter. Its connections and presentation
 * are authored here; selection commands own changes to connected reports. */
export function prepareSlicerCreation(state: Immutable<WorkbookState>, command: Immutable<Extract<WorkbookCommand, {kind: "slicer.create"}>>,
  budget: CalculationBudget): Preparation<WorkbookState> {
  try {
    const definition = readDocumentRecord(command.definition, ["sheetId", "name", "anchor", "zIndex", "slicer"]);
    const slicer = readDocumentRecord(definition.slicer, ["sourceId", "fieldId", "pivotTableIds", "presentation", "timelineLevel"]);
    const {document} = state;
    if (typeof definition.sheetId !== "string" || !Object.hasOwn(document.sheets, definition.sheetId))
      return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
    const protection = document.sheets[definition.sheetId].protection;
    if (protection && !protection.permissions.editObjects)
      return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection prevents creating slicers."};
    const cursor = state.identities.nextObject;
    if (!Number.isSafeInteger(cursor) || cursor < 1 || cursor >= Number.MAX_SAFE_INTEGER)
      return {status: "rejected", code: "identityExhausted", message: "Sheet object identity allocation is exhausted."};
    const id = `object-${cursor}`;
    if (Object.hasOwn(document.sheetObjects, id)) throw new TypeError("Sheet object identity already exists.");
    const decoded = decodeDocumentObjects({[id]: {...definition, slicer, id, kind: "slicer"}}, {
      sheets: document.sheets, tables: document.tables, names: document.namedRanges,
      sources: document.pivotSources, pivots: document.pivotTables,
    }, budget);
    const created = decoded[id];
    if (created.kind === "slicer" && created.slicer.presentation === "timeline")
      validateTimelineField(captureCandidatePivotSource(state, created.slicer.sourceId, budget).fields, created.slicer.fieldId, budget);
    const objects: Record<string, Immutable<SheetObject>> = Object.create(null);
    for (const key in document.sheetObjects) {
      if (!Object.hasOwn(document.sheetObjects, key)) continue;
      budget.charge("maxMaterializedCells", 1);
      objects[key] = document.sheetObjects[key];
    }
    objects[id] = decoded[id];
    return {status: "prepared", state: ownData({...state, identities: {...state.identities, nextObject: cursor + 1},
      document: {...document, sheetObjects: objects}})};
  } catch (error) {
    if (error instanceof PivotSourceResolutionError) return {status: "rejected", code: error.code, message: error.message};
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected", code: "invalidSlicer", message: error.message};
    throw error;
  }
}
