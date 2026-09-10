import {DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT, isPivotPercentageValueCalculation} from "@msheet/pivot";
import {restoreDomainData} from "../model/domain-data";
import type { NormalizedPivotDefinition } from "@msheet/core/pivot-definition";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { StoredDomain } from "../model/value";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord } from "../model/document-record";
import { decodeDocumentPivotMeasures } from "./document-pivot-measures";
import { decodeDocumentPivotTree } from "./document-pivot-tree";
import { decodeDocumentPivotResultCells } from "./document-pivot-result-cells";

/** Compose structural result checks against the saved effective definition and
 * captured record count. Recalculated aggregate/coverage verification is separate;
 * accepting this payload does not by itself authorize publication. */
export function decodeDocumentPivotResult(input: unknown, definition: Immutable<StoredDomain<NormalizedPivotDefinition>>, capturedRecordCount: number, budget: CalculationBudget) {
  const value = readDocumentRecord(input, ["rowTree", "columnTree", "measures", "cells", "groupCells", "sourceRecordCount", "includedRecordCount"]);
  if (!Number.isSafeInteger(capturedRecordCount) || capturedRecordCount < 0 || value.sourceRecordCount !== capturedRecordCount
    || typeof value.includedRecordCount !== "number" || !Number.isSafeInteger(value.includedRecordCount)
    || value.includedRecordCount < 0 || value.includedRecordCount > capturedRecordCount) throw new TypeError("Pivot result counts disagree with the captured source.");
  const measures = decodeDocumentPivotMeasures(value.measures, budget);
  // Calculated percentage measures acquire a result-only default format. The
  // authored/effective definition retains the user's explicit format choice.
  const expectedMeasures = definition.measures.map(measure => isPivotPercentageValueCalculation(restoreDomainData(measure.valueCalculation)) && !measure.displayFormat
    ? {...measure, displayFormat: DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT} : measure);
  if (!equalData(measures, expectedMeasures)) throw new TypeError("Pivot result measures disagree with the effective definition.");
  const rowTree = decodeDocumentPivotTree(value.rowTree, definition.rowFieldIds, capturedRecordCount, budget);
  const columnTree = decodeDocumentPivotTree(value.columnTree, definition.columnFieldIds, capturedRecordCount, budget);
  const measureIds = measures.map(measure => measure.id);
  const cells = decodeDocumentPivotResultCells(value.cells, rowTree, columnTree, measureIds, value.includedRecordCount, budget);
  const groupCells = decodeDocumentPivotResultCells(value.groupCells, rowTree, columnTree, measureIds, value.includedRecordCount, budget);
  return ownData({rowTree, columnTree, measures, cells, groupCells, sourceRecordCount: capturedRecordCount, includedRecordCount: value.includedRecordCount});
}
