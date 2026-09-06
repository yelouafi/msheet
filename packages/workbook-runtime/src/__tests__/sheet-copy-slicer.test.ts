import { expect, it } from "vitest";
import { copySheetSlicer } from "../features/sheet-copy-slicer";
import { decodeDocumentSlicer } from "../features/document-slicer";
import { ownData } from "../internal/owned-data";
import type { PivotSlicerSheetObjectSpec } from "@msheet/core/types";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const mapping = {pivots: {local: "new-local"}, pivotSources: {source: "new-source"}, sourceFields: {source: {amount: "new-amount"}}};
const slicer = ownData<PivotSlicerSheetObjectSpec>({sourceId: "source", fieldId: "amount", pivotTableIds: ["local", "external"],
  selectedMemberKeys: ["string:7:Retired"], presentation: "timeline", timelineLevel: "month"});

it("connects a copied local-source slicer only to copied reports while preserving selection", () => {
  const copied = copySheetSlicer(slicer, mapping, budget());
  expect(copied).toEqual({...slicer, sourceId: "new-source", fieldId: "new-amount", pivotTableIds: ["new-local"]});
  expect(decodeDocumentSlicer(JSON.parse(JSON.stringify(copied)), {"new-source": {fieldIds: ["new-amount"]}},
    {"new-local": {sourceId: "new-source"}, external: {sourceId: "source"}}, budget())).toEqual(copied);
  expect(slicer.pivotTableIds).toEqual(["local", "external"]);
});

it("retains external connections when the source is shared or none of the slicer's reports are copied", () => {
  const shared = copySheetSlicer(slicer, {...mapping, pivotSources: {}, sourceFields: {}}, budget());
  expect(shared).toEqual({...slicer, pivotTableIds: ["new-local", "external"]});
  expect(decodeDocumentSlicer(shared, {source: {fieldIds: ["amount"]}},
    {"new-local": {sourceId: "source"}, external: {sourceId: "source"}}, budget())).toEqual(shared);
  const externalOnly = ownData({...slicer, pivotTableIds: ["external"]});
  expect(copySheetSlicer(externalOnly, mapping, budget())).toEqual(externalOnly);
});

it("rejects incomplete source mappings, duplicate destinations and resource exhaustion", () => {
  expect(() => copySheetSlicer(slicer, {...mapping, sourceFields: {}}, budget())).toThrow("source field");
  expect(() => copySheetSlicer(slicer, {...mapping, pivots: {local: "same", external: "same"}}, budget())).toThrow("report connection");
  expect(() => copySheetSlicer(slicer, mapping, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
  expect(slicer.sourceId).toBe("source");
});
