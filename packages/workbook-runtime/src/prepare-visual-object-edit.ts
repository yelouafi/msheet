import {validatePivotChartEdit} from "./features/validate-pivot-chart-edit";
import type { SheetObject } from "./model/chart";
import type { WorkbookCommand } from "./commands";

import type { WorkbookState } from "./model/workbook";
import { ownData, type Immutable } from "./internal/owned-data";
import { equalData } from "./internal/equal-data";
import type { Preparation } from "./internal/command-coordinator";
import { CalculationLimitError, type CalculationBudget } from "./model/calculation-limits";
import { readDocumentRecord } from "./model/document-record";
import { decodeDocumentObjectHeaders } from "./features/document-object-headers";
import { decodeDocumentChart } from "./features/document-chart";
import { decodeDocumentImage } from "./features/document-image";
import { retainChartCategoryStyles } from "./chart-series-source";
import { readWorkbookChartData } from "./read-workbook-chart-data";
import { DEFAULT_CALCULATION_LIMITS, type CalculationLimits } from "./model/calculation-limits";

/** Root composition owns catalog replacement; payload decoders receive only
 * document data and resource accounting, never workbook mutation authority. */
export function prepareVisualObjectEdit(state: Immutable<WorkbookState>, command: Immutable<Extract<WorkbookCommand, {kind: "image.create" | "image.update" | "image.delete" | "chart.create" | "chart.update" | "chart.delete"}>>,
  budget: CalculationBudget, limits: CalculationLimits = DEFAULT_CALCULATION_LIMITS): Preparation<WorkbookState> {
  const {document} = state;
  const kind = command.kind.startsWith("image.") ? "image" : "chart";
  const protectedRejection = {status: "rejected", code: "worksheetProtected", message: "Worksheet protection prevents editing sheet objects."} as const;
  function canEdit(sheetId: string) {
    const protection = document.sheets[sheetId].protection;
    return !protection || protection.permissions.editObjects;
  }
  function object(id: string) {
    if (typeof id !== "string" || !Object.hasOwn(document.sheetObjects, id) || document.sheetObjects[id].kind !== kind)
      throw new TypeError(`The ${kind} does not exist.`);
    return document.sheetObjects[id];
  }
  try {
    let nextObject = state.identities.nextObject;
    let replacement: Immutable<SheetObject> | undefined;
    let removed: Set<string> | undefined;
    if (command.kind === "image.delete" || command.kind === "chart.delete") {
      if (!Array.isArray(command.objectIds)) throw new TypeError("Expected object IDs.");
      budget.charge("maxMaterializedCells", command.objectIds.length);
      removed = new Set(command.objectIds);
      for (const id of removed) {
        budget.charge("maxCellReads", 1);
        if (!canEdit(object(id).sheetId)) return protectedRejection;
      }
      if (!removed.size) return {status: "unchanged"};
    } else {
      const definition = readDocumentRecord(command.definition, ["sheetId", "name", "anchor", "zIndex", kind]);
      if (typeof definition.sheetId !== "string" || !Object.hasOwn(document.sheets, definition.sheetId))
        return {status: "rejected", code: "missingSheet", message: "The worksheet does not exist."};
      if (!canEdit(definition.sheetId)) return protectedRejection;
      const previous = command.kind === "image.update" || command.kind === "chart.update" ? object(command.objectId) : undefined;
      if (previous && !canEdit(previous.sheetId)) return protectedRejection;
      if (!previous && (!Number.isSafeInteger(nextObject) || nextObject < 1 || nextObject >= Number.MAX_SAFE_INTEGER))
        return {status: "rejected", code: "identityExhausted", message: "Sheet object identity allocation is exhausted."};
      const id = previous?.id ?? `object-${nextObject}`;
      if (!previous && Object.hasOwn(document.sheetObjects, id)) throw new TypeError("Sheet object identity already exists.");
      const raw = {...definition, id, kind};
      const headers = decodeDocumentObjectHeaders({[id]: raw}, {[definition.sheetId]: document.sheets[definition.sheetId]}, budget);
      replacement = kind === "image"
        ? ownData({...headers[id], kind: "image", image: decodeDocumentImage(definition.image, budget)})
        : ownData({...headers[id], kind: "chart", ...(definition.chart === undefined ? {} : {
          chart: decodeDocumentChart(definition.chart, {sheets: document.sheets, tables: document.tables,
            names: document.namedRanges, pivots: document.pivotTables, sheetId: definition.sheetId}, budget,
          // A source change keeps only the category styles that still style a category.
          previous?.kind === "chart" ? chart => equalData(previous.chart?.source, chart.source) ? chart
            : retainChartCategoryStyles(previous.chart ?? {}, chart, candidate => new Map((readWorkbookChartData(state, definition.sheetId as string,
              {...candidate, dataOptions: {...candidate.dataOptions, includeFilteredRows: true, includeHiddenRows: true, includeHiddenColumns: true}}, limits, budget)?.categories ?? [])
              .flatMap(category => category.presentationIndex === undefined ? [] : [[category.index, category.presentationIndex] as const]))) : undefined),
        })});
      if (replacement.kind === "chart") validatePivotChartEdit(replacement.chart, budget);
      if (previous && equalData(previous, replacement)) return {status: "unchanged"};
      if (!previous) nextObject++;
    }
    const objects: Record<string, Immutable<SheetObject>> = Object.create(null);
    for (const id in document.sheetObjects) {
      if (!Object.hasOwn(document.sheetObjects, id)) continue;
      budget.charge("maxMaterializedCells", 1);
      if (!removed?.has(id)) objects[id] = document.sheetObjects[id];
    }
    if (replacement) { budget.charge("maxMaterializedCells", 1); objects[replacement.id] = replacement; }
    return {status: "prepared", state: ownData({...state, identities: {...state.identities, nextObject},
      document: {...document, sheetObjects: objects}})};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return {status: "rejected", code: kind === "image" ? "invalidImage" : "invalidChart", message: error.message};
    throw error;
  }
}
