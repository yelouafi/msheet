import { expect, it } from "vitest";
import { storeDomainData } from "../model/domain-data";
import type { PivotDefinition } from "@msheet/core/pivot-definition";
import { validatePivotFieldRemoval } from "../features/pivot-field-removal";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const empty: PivotDefinition = {rowFieldIds: [], columnFieldIds: [], measures: [], filters: []};
const removed = new Set(["retired"]);

it("checks secondary authored field uses as well as axes and measure sources", () => {
  const definitions: PivotDefinition[] = [
    {...empty, rowFieldIds: ["retired"]}, {...empty, columnFieldIds: ["retired"]},
    {...empty, showItemsWithNoDataFieldIds: ["retired"]},
    {...empty, subtotals: [{fieldId: "retired", mode: "automatic"}]},
    {...empty, filters: [{id: "f", kind: "items", fieldId: "retired", mode: "include", items: []}]},
    {...empty, sort: [{fieldId: "retired", direction: "ascending", by: {kind: "label"}}]},
    {...empty, manualGroupings: [{fieldId: "retired", fieldName: "Group", groups: []}]},
    {...empty, measures: [{id: "m", sourceFieldId: "retired", caption: "Sum", summarizeBy: "sum"}]},
    {...empty, measures: [{id: "m", sourceFieldId: "kept", caption: "Sum", summarizeBy: "sum", valueCalculation: {kind: "runningTotal", baseFieldId: "retired"}}]},
  ];
  for (const definition of definitions) expect(() => validatePivotFieldRemoval(removed, storeDomainData(definition), budget())).toThrow("still uses");
});

it("ignores captions/member values and honors the shared terminal budget", () => {
  const definition: PivotDefinition = {...empty, rowFieldIds: ["kept"],
    filters: [{id: "retired", kind: "items", fieldId: "kept", mode: "include", items: ["retired"]}],
    measures: [{id: "retired", sourceFieldId: "kept", caption: "retired", summarizeBy: "sum"}]};
  expect(() => validatePivotFieldRemoval(removed, storeDomainData(definition), budget())).not.toThrow();
  expect(() => validatePivotFieldRemoval(removed, storeDomainData(definition), createCalculationBudget(resolveCalculationLimits({maxDependencyEdges: 1})))).toThrow("limit");
});
