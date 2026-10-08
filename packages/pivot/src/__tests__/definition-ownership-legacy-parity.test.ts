import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {normalizePivotDefinition, type PivotDefinition} from "../index";
const region = "sales-source:field:1";
const base: PivotDefinition = {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales-source:field:2", caption: "Sum of Sales", summarizeBy: "sum"}]};
it("owns the original style options when normalizing a durable definition", () => {
  const definition: PivotDefinition = {...base, style: {styleId: "mediumGreen", showRowHeaders: true, showColumnHeaders: true, bandedRows: true, bandedColumns: false}};
  const clone = normalizePivotDefinition(definition);
  expect(clone.style).toEqual(definition.style); expect(clone.style).not.toBe(definition.style);
  clone.style.bandedRows = false; expect(definition.style?.bandedRows).toBe(true);
});
it("owns the original show-items-with-no-data identities", () => {
  const definition: PivotDefinition = {...base, showItemsWithNoDataFieldIds: [region]};
  const clone = normalizePivotDefinition(definition);
  expect(clone.showItemsWithNoDataFieldIds).toEqual(definition.showItemsWithNoDataFieldIds);
  expect(clone.showItemsWithNoDataFieldIds).not.toBe(definition.showItemsWithNoDataFieldIds);
  expect(Reflect.set(clone.showItemsWithNoDataFieldIds, "0", "changed")).toBe(true); expect(definition.showItemsWithNoDataFieldIds).toEqual([region]);
});
it("owns the original date grouping rules and nested levels", () => {
  const definition: PivotDefinition = {...base, dateGroupings: [{fieldId: region, levels: ["year", "quarter", "month"]}]};
  const clone = normalizePivotDefinition(definition);
  expect(clone.dateGroupings).toEqual(definition.dateGroupings); expect(clone.dateGroupings).not.toBe(definition.dateGroupings);
  expect(clone.dateGroupings[0]).not.toBe(definition.dateGroupings?.[0]); expect(clone.dateGroupings[0].levels).not.toBe(definition.dateGroupings?.[0].levels);
  expect(Reflect.set(clone.dateGroupings[0].levels, "0", "day")).toBe(true); expect(definition.dateGroupings?.[0].levels).toEqual(["year", "quarter", "month"]);
});
it("owns the original numeric grouping rules and numeric bounds", () => {
  const definition: PivotDefinition = {...base, numericGroupings: [{fieldId: region, start: numberBackend.fromNumber(0), end: numberBackend.fromNumber(100), step: numberBackend.fromNumber(10)}]};
  const clone = normalizePivotDefinition(definition);
  expect(clone.numericGroupings).toEqual(definition.numericGroupings); expect(clone.numericGroupings).not.toBe(definition.numericGroupings);
  expect(clone.numericGroupings[0]).not.toBe(definition.numericGroupings?.[0]);
  for (const bound of ["start", "end", "step"] as const) expect(clone.numericGroupings[0][bound]).not.toBe(definition.numericGroupings?.[0][bound]);
  clone.numericGroupings[0].start = numberBackend.fromNumber(5); expect(definition.numericGroupings?.[0].start).toEqual(numberBackend.fromNumber(0));
});
