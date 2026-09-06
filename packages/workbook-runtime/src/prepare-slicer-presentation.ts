import { PivotSourceResolutionError } from "@msheet/pivot";
import { captureCandidatePivotSource } from "./prepare-pivot-refresh";
import { validateTimelineField } from "./features/slicer-timeline";
import type { WorkbookCommand } from "./commands";
import type { WorkbookState } from "./model/workbook";
import { ownData, type Immutable } from "./internal/owned-data";
import { equalData } from "./internal/equal-data";
import type { Preparation } from "./internal/command-coordinator";
import { CalculationLimitError, type CalculationBudget } from "./model/calculation-limits";
import { readDocumentRecord } from "./model/document-record";
import { decodeDocumentObjects } from "./decode-document-objects";

/** Presentation cannot write a slicer's source, connections or selection. */
export function prepareSlicerPresentation(state: Immutable<WorkbookState>, command: Immutable<Extract<WorkbookCommand, {kind: "slicer.setPresentation"}>>,
  budget: CalculationBudget): Preparation<WorkbookState> {
  try {
    const {document} = state;
    if (typeof command.objectId !== "string" || !Object.hasOwn(document.sheetObjects, command.objectId)) throw new TypeError("Slicer does not exist.");
    const object = document.sheetObjects[command.objectId];
    if (object.kind !== "slicer") throw new TypeError("Object is not a slicer.");
    const definition = readDocumentRecord(command.definition, ["sheetId", "name", "anchor", "zIndex", "presentation", "timelineLevel"]);
    if (typeof definition.sheetId !== "string" || !Object.hasOwn(document.sheets, definition.sheetId))
      return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
    if (definition.presentation !== "list" && definition.presentation !== "timeline") throw new TypeError("Expected list or timeline presentation.");
    for (const id of [object.sheetId, definition.sheetId]) {
      const protection = document.sheets[id].protection;
      if (protection && !protection.permissions.editObjects)
        return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection prevents editing slicer presentation."};
    }
    const {presentation: _presentation, timelineLevel: _level, ...retained} = object.slicer;
    const {presentation, timelineLevel, ...header} = definition;
    const next = decodeDocumentObjects({[object.id]: {...header, id: object.id, kind: "slicer", slicer: {...retained, presentation,
      ...(timelineLevel === undefined ? {} : {timelineLevel})}}}, {
      sheets: document.sheets, tables: document.tables, names: document.namedRanges, sources: document.pivotSources, pivots: document.pivotTables,
    }, budget)[object.id];
    if (equalData(next, object)) return {status: "unchanged"};
    if (next.kind === "slicer" && next.slicer.presentation === "timeline" && object.slicer.presentation !== "timeline")
      validateTimelineField(captureCandidatePivotSource(state, next.slicer.sourceId, budget).fields, next.slicer.fieldId, budget);
    for (const id in document.sheetObjects) if (Object.hasOwn(document.sheetObjects, id)) budget.charge("maxMaterializedCells", 1);
    return {status: "prepared", state: ownData({...state, document: {...document, sheetObjects: {...document.sheetObjects, [object.id]: next}}})};
  } catch (error) {
    if (error instanceof PivotSourceResolutionError) return {status: "rejected", code: error.code, message: error.message};
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected", code: "invalidSlicerPresentation", message: error.message};
    throw error;
  }
}
