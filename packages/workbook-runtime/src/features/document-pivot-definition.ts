import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import type { NormalizedPivotDefinition } from "@msheet/core/pivot-definition";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import type { StoredDomain } from "../model/value";
import { decodeDocumentPivotFilters } from "./document-pivot-filters";
import { decodeDocumentPivotMeasures } from "./document-pivot-measures";
import { decodeDocumentPivotGroupings } from "./document-pivot-groupings";

const fields = {rowFieldIds: true, columnFieldIds: true, filters: true, measures: true, collapsedRowMemberIds: true, collapsedColumnMemberIds: true,
  grandTotalMode: true, subtotals: true, reportLayout: true, repeatItemLabels: true, dateGroupings: true, numericGroupings: true, manualGroupings: true,
  showItemsWithNoDataFieldIds: true, sort: true, style: true} satisfies Record<keyof NormalizedPivotDefinition, true>;

/** Decode the complete saved definition without applying authoring defaults.
 * Source/derived-field and retained-member semantics must be validated with the
 * reconstructed source; this participant never computes or refreshes a Pivot. */
export function decodeDocumentPivotDefinition(input: unknown, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend) {
  const value = record(input, Object.keys(fields));
  const list = (input: unknown) => {
    if (!Array.isArray(input)) throw new TypeError("Expected saved Pivot definition list.");
    budget.charge("maxMaterializedCells", input.length);
    const result: unknown[] = [];
    for (let index = 0; index < input.length; index++) {
      const field = Object.getOwnPropertyDescriptor(input, String(index));
      if (!field || !("value" in field)) throw new TypeError("Invalid saved Pivot list entry.");
      result.push(field.value);
    }
    return result;
  };
  const identity = (input: unknown) => {
    if (typeof input !== "string" || !input.trim()) throw new TypeError("Invalid Pivot definition identity.");
    return input;
  };
  const ids = (input: unknown) => {
    const seen = new Set<string>();
    return list(input).map(input => {
      const id = identity(input);
      if (seen.has(id)) throw new TypeError("Duplicate Pivot definition identity.");
      seen.add(id); return id;
    });
  };
  const option = <T extends string>(input: unknown, options: readonly T[]): T => {
    if (typeof input !== "string" || !options.includes(input as T)) throw new TypeError("Invalid saved Pivot presentation option.");
    return input as T;
  };
  const rowFieldIds = ids(value.rowFieldIds), columnFieldIds = ids(value.columnFieldIds);
  const axes = new Set(rowFieldIds);
  if (columnFieldIds.some(id => axes.has(id))) throw new TypeError("Pivot field appears on both axes.");
  const style = record(value.style, ["styleId", "showRowHeaders", "showColumnHeaders", "bandedRows", "bandedColumns"]);
  if (typeof value.repeatItemLabels !== "boolean" || typeof style.showRowHeaders !== "boolean" || typeof style.showColumnHeaders !== "boolean"
    || typeof style.bandedRows !== "boolean" || typeof style.bandedColumns !== "boolean") throw new TypeError("Invalid saved Pivot presentation flag.");
  const subtotalIds = new Set<string>(), sortIds = new Set<string>();
  const subtotals = list(value.subtotals).map(input => {
    const value = record(input, ["fieldId", "mode"]), fieldId = identity(value.fieldId);
    if (subtotalIds.has(fieldId)) throw new TypeError("Duplicate Pivot subtotal field.");
    subtotalIds.add(fieldId); return {fieldId, mode: option(value.mode, ["none", "automatic"])};
  });
  const sort = list(value.sort).map(input => {
    const value = record(input, ["fieldId", "direction", "by"]), fieldId = identity(value.fieldId), by = record(value.by, ["kind", "measureId"]);
    if (sortIds.has(fieldId)) throw new TypeError("Duplicate Pivot sort field.");
    sortIds.add(fieldId);
    if (by.kind === "label") record(by, ["kind"]);
    else if (by.kind !== "value") throw new TypeError("Invalid Pivot sort target.");
    return {fieldId, direction: option(value.direction, ["ascending", "descending"]),
      by: by.kind === "label" ? {kind: "label" as const} : {kind: "value" as const, measureId: identity(by.measureId)}};
  });
  const definition = {rowFieldIds, columnFieldIds, filters: decodeDocumentPivotFilters(value.filters, budget), measures: decodeDocumentPivotMeasures(value.measures, budget),
    collapsedRowMemberIds: ids(value.collapsedRowMemberIds), collapsedColumnMemberIds: ids(value.collapsedColumnMemberIds),
    grandTotalMode: option(value.grandTotalMode, ["rowsAndColumns", "rowsOnly", "columnsOnly", "off"]), subtotals,
    reportLayout: option(value.reportLayout, ["compact", "outline", "tabular"]), repeatItemLabels: value.repeatItemLabels,
    ...decodeDocumentPivotGroupings(value.dateGroupings, value.numericGroupings, value.manualGroupings, budget, numericBackend),
    showItemsWithNoDataFieldIds: ids(value.showItemsWithNoDataFieldIds), sort,
    style: {styleId: option(style.styleId, ["none", "lightGreen", "mediumGreen"]), showRowHeaders: style.showRowHeaders,
      showColumnHeaders: style.showColumnHeaders, bandedRows: style.bandedRows, bandedColumns: style.bandedColumns},
  } satisfies StoredDomain<NormalizedPivotDefinition>;
  return ownData(definition);
}
