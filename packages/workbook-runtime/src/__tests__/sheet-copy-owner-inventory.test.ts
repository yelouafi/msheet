import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareWorkbookSheetCopyIdentities } from "../prepare-sheet-copy-identities";
import { prepareWorkbookSheetCopyOwners } from "../prepare-sheet-copy-owners";
import { copySheetTable } from "../features/sheet-copy-table";
import { copySheetPivotSource } from "../features/sheet-copy-pivot-source";
import { prepareWorkbookSheetCopyPivots } from "../prepare-sheet-copy-pivots";
import { decodeDocumentCalculatedPivot } from "../features/document-calculated-pivot";
import { prepareWorkbookSheetCopyObjects } from "../prepare-sheet-copy-objects";
import { validateDocumentSlicerFilters } from "../features/document-slicer-filters";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("copies local shared Pivot sources once and preserves external source ownership", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "External"});
  for (const sheetId of ["sheet-1", "sheet-2"]) await runtime.execute({kind: "cells.write", sheetId,
    writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "5"}]});
  const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  for (const [index, sourceSheetId] of ["sheet-1", "sheet-2"].entries()) expect((await runtime.execute({kind: "pivot.create", name: `Report${index}`, sheetId: "sheet-1",
    anchor: {row: 4 + index * 6, col: 2}, source: {kind: "range", sheetId: sourceSheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}},
      fieldIds: ["amount"], refreshPolicy: "manual"}, definition})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Shared", sheetId: "sheet-1", anchor: {row: 20, col: 2},
    source: {kind: "existing", sourceId: "pivot-source-1"}, definition})).status).toBe("committed");
  expect((await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1", "pivot-3"]}}})).status).toBe("committed");
  expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 5}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]})).status).toBe("committed");
  const before = runtime.read().state, plan = prepareWorkbookSheetCopyIdentities(before, "sheet-1", budget());
  expect(Object.keys(plan.mapping.pivots)).toEqual(["pivot-1", "pivot-2", "pivot-3"]);
  expect(Object.keys(plan.mapping.pivotSources)).toEqual(["pivot-source-1"]);
  expect(Object.keys(plan.mapping.pivotFields)).toEqual(["amount"]);
  expect(Object.keys(plan.mapping.sheets)).toEqual(["sheet-1"]);
  expect(runtime.read().state).toBe(before);
  expect(prepareWorkbookSheetCopyIdentities(before, "sheet-1", budget())).toEqual(plan);
  const owners = prepareWorkbookSheetCopyOwners(before, "sheet-1", budget());
  expect(owners.names.pivots).toEqual({"pivot-1": "Report0_2", "pivot-2": "Report1_2", "pivot-3": "Shared_2"});
  expect(owners.bindings.pivotIds).toEqual(plan.mapping.pivots);
  expect(owners.bindings.target.id).toBe(plan.mapping.sheets["sheet-1"]);
  const sourceCopy = copySheetPivotSource(before.document.pivotSources["pivot-source-1"]!, owners.mapping, budget());
  expect(sourceCopy).toMatchObject({id: owners.mapping.pivotSources["pivot-source-1"], sheetId: owners.bindings.target.id,
    fieldIds: [owners.mapping.pivotFields.amount], refreshPolicy: "manual"});
  expect(() => copySheetPivotSource(before.document.pivotSources["pivot-source-2"]!, owners.mapping, budget())).toThrow("source owner");
  const pivots = prepareWorkbookSheetCopyPivots(before, owners, budget());
  expect(Object.keys(pivots.sources)).toEqual([owners.mapping.pivotSources["pivot-source-1"]]);
  const local = pivots.reports[owners.mapping.pivots["pivot-1"]!]!;
  const external = pivots.reports[owners.mapping.pivots["pivot-2"]!]!;
  const shared = pivots.reports[owners.mapping.pivots["pivot-3"]!]!;
  expect(local).toMatchObject({name: "Report0_2", sheetId: owners.bindings.target.id,
    sourceId: owners.mapping.pivotSources["pivot-source-1"], definition: {measures: [{id: "sum", sourceFieldId: owners.mapping.pivotFields.amount}]}});
  expect(shared.sourceId).toBe(local.sourceId);
  expect(shared.definition.measures[0]!.sourceFieldId).toBe(local.definition.measures[0]!.sourceFieldId);
  expect(external).toMatchObject({sourceId: "pivot-source-2", definition: {measures: [{id: "sum", sourceFieldId: "amount"}]}});
  expect(pivots.reportFields[external.id]).toEqual({});
  const retained = pivots.calculations[local.id]!;
  expect(retained.sourceSnapshot.records).toEqual([{[owners.mapping.pivotFields.amount!]: {kind: "number", value: 5}}]);
  expect(retained.sourceRevision).toBe(before.calculation.pivots["pivot-1"]!.sourceRevision);
  expect(retained.resultRevision).toBe(before.calculation.pivots["pivot-1"]!.resultRevision);
  expect(decodeDocumentCalculatedPivot(JSON.parse(JSON.stringify(retained)), pivots.sources[local.sourceId]!, budget())).toEqual(retained);
  expect(pivots.calculations[external.id]!.sourceSnapshot).toBe(before.calculation.pivots["pivot-2"]!.sourceSnapshot);
  const objects = prepareWorkbookSheetCopyObjects(before, owners, pivots, budget());
  expect(() => validateDocumentSlicerFilters({...before.document.sheetObjects, ...objects},
    {...before.document.pivotTables, ...pivots.reports}, budget())).not.toThrow();
  expect(local.definition.filters[0]).toMatchObject({id: `pivot-slicer-filter:${owners.mapping.objects["object-1"]}`,
    slicerId: owners.mapping.objects["object-1"], fieldId: owners.mapping.pivotFields.amount, items: [{kind: "number", value: 5}]});
  expect(runtime.read().state).toBe(before);
});

it("prepares one coherent name and identity plan using owners outside the copied sheet", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  expect((await runtime.execute({kind: "sheet.create", name: "sheet1 (2)"})).status).toBe("committed");
  for (const [sheetId, name] of [["sheet-1", "Sales"], ["sheet-2", "Sales_2"]] as const)
    expect((await runtime.execute({kind: "table.create", sheetId, name, start: {row: 0, col: 0}, end: {row: 2, col: 0}})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setRange", name: "Sales_3", sheetId: "sheet-2", start: {row: 4, col: 0},
    scope: {kind: "worksheet", sheetId: "sheet-2"}})).status).toBe("committed");
  const before = runtime.read().state;
  const plan = prepareWorkbookSheetCopyOwners(before, "sheet-1", budget());
  expect(plan.names).toEqual({sheets: {"sheet-1": "Sheet1 (3)"}, tables: {"table-1": "Sales_4"}, pivots: {}, objects: {}});
  expect(plan.bindings).toEqual({source: {id: "sheet-1", name: "Sheet1"}, target: {id: "sheet-3", name: "Sheet1 (3)"},
    tables: [{from: "Sales", to: "Sales_4"}], pivotIds: {}});
  expect(Object.keys(plan.mapping.tables)).toEqual(["table-1"]);
  const table = copySheetTable(before.document.tables["table-1"]!, {
    id: plan.mapping.tables["table-1"]!, name: plan.names.tables["table-1"]!, columnIds: plan.mapping.columns,
  }, plan.bindings, budget());
  expect(table).toMatchObject({id: "table-3", name: "Sales_4", sheetId: "sheet-3"});
  expect(table.columns.map(column => column.id)).toEqual(before.document.tables["table-1"]!.columns.map(column => plan.mapping.columns[column.id]));
  expect(Object.isFrozen(plan.bindings.tables)).toBe(true);
  expect(runtime.read().state).toBe(before);
  expect(() => prepareWorkbookSheetCopyOwners(before, "sheet-1",
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 2})))).toThrow("maxMaterializedCells");
  expect(runtime.read().state).toBe(before);
});

it("inventories object names across sheets but reserves identities only for copied objects", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  expect((await runtime.execute({kind: "sheet.create", name: "Other"})).status).toBe("committed");
  for (const [sheetId, name] of [["sheet-1", "Chart"], ["sheet-2", "Chart (2)"]] as const)
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name, zIndex: 1,
      anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "column"}}})).status).toBe("committed");
  const before = runtime.read().state, plan = prepareWorkbookSheetCopyOwners(before, "sheet-1", budget());
  expect(plan.names.objects).toEqual({"object-1": "Chart (3)"});
  expect(plan.mapping.objects).toEqual({"object-1": "object-3"});
  const objects = prepareWorkbookSheetCopyObjects(before, plan, {sourceFields: {}, reportFields: {}}, budget());
  expect(objects["object-3"]).toEqual({...before.document.sheetObjects["object-1"], id: "object-3", name: "Chart (3)", sheetId: plan.bindings.target.id});
  expect(Object.isFrozen(objects["object-3"])).toBe(true);
  expect(runtime.read().state).toBe(before);
});
