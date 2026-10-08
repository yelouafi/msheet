import { expect, it, vi } from "vitest";
import { createWorkbookRuntime, type WorkbookDocument } from "@msheet/workbook-runtime";
import { decodeDocumentPivotCalculations } from "../features/document-pivot-calculations";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { Immutable } from "../internal/owned-data";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const decode = (document: Immutable<WorkbookDocument>, input: unknown = document.results.pivots) =>
  decodeDocumentPivotCalculations(input, document.pivotTables, document.pivotSources, document.settings.locale, budget());
async function fixture(refreshPolicy: "manual" | "onSourceChange" = "manual") {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  expect((await runtime.execute({kind: "pivot.create", name: "First", sheetId: "sheet-1", anchor: {row: 0, col: 3},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy}, definition})).status).toBe("committed");
  const sourceId = runtime.snapshot().document().pivotTables["pivot-1"].sourceId;
  expect((await runtime.execute({kind: "pivot.create", name: "Second", sheetId: "sheet-1", anchor: {row: 5, col: 3},
    source: {kind: "existing", sourceId}, definition})).status).toBe("committed");
  return runtime;
}

it("reconstructs complete shared-source catalogs, including older manual results", async () => {
  const runtime = await fixture(), before = runtime.snapshot().document();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]});
  const document = runtime.snapshot().document();
  const input = JSON.parse(JSON.stringify(document.results.pivots)), decoded = decode(document, input);
  expect(decoded).toEqual(before.results.pivots);
  input["pivot-2"].sourceSnapshot.records[0].amount.value = 100;
  expect(decoded["pivot-2"].sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 3});
  expect(Object.isFrozen(decoded)).toBe(true);
  expect(decode(createWorkbookRuntime({}, () => {}).snapshot().document())).toEqual({});
});

it("rejects missing, extra, orphaned and accessor-backed result entries", async () => {
  const document = (await fixture()).snapshot().document(), results = document.results.pivots;
  for (const input of [{}, {"pivot-1": results["pivot-1"]}, {...results, extra: results["pivot-1"]},
    {"pivot-1": results["pivot-1"], orphan: results["pivot-2"]}, {"pivot-1": results["pivot-1"], "pivot-2": undefined}]) {
    expect(() => decode(document, input)).toThrow(TypeError);
  }
  const getter = vi.fn(), input = {...results}; Object.defineProperty(input, "pivot-2", {get: getter});
  expect(() => decode(document, input)).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
});

it("rejects a valid retained result belonging to a different authored definition", async () => {
  const document = (await fixture()).snapshot().document(), owner = document.pivotTables["pivot-2"];
  const changed = {...document, pivotTables: {...document.pivotTables, [owner.id]: {...owner,
    definition: {...owner.definition, measures: owner.definition.measures.map(measure => ({...measure, caption: "Different"}))}}}};
  expect(() => decode(changed)).toThrow(TypeError);
  expect(() => decode({...document, pivotSources: {}})).toThrow(TypeError);
});

it("requires current revisions and locale for automatic results", async () => {
  const runtime = await fixture("onSourceChange"), before = runtime.snapshot().document();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]});
  const document = runtime.snapshot().document();
  expect(decode(document)).toEqual(document.results.pivots);
  expect(() => decode(document, before.results.pivots)).toThrow("stale");
  expect(() => decode({...document, settings: {...document.settings, locale: "fr-FR"}})).toThrow("stale");
  const manual = (await fixture()).snapshot().document();
  expect(decode({...manual, settings: {...manual.settings, locale: "fr-FR"}})).toEqual(manual.results.pivots);
});

it("rejects source metadata changes hidden behind an unchanged revision", async () => {
  const document = (await fixture()).snapshot().document(), sourceId = document.pivotTables["pivot-1"].sourceId;
  const source = document.pivotSources[sourceId];
  if (source.kind !== "range") throw new Error("Expected range source.");
  expect(() => decode({...document, pivotSources: {...document.pivotSources, [sourceId]: {...source,
    range: {...source.range, end: {row: 2, col: 0}}}}})).toThrow(TypeError);
});

it("shares one reconstruction budget across owners without publishing partial work", async () => {
  const runtime = await fixture(), document = runtime.snapshot().document();
  const probe = budget();
  decodeDocumentPivotCalculations({"pivot-1": document.results.pivots["pivot-1"]}, {"pivot-1": document.pivotTables["pivot-1"]}, document.pivotSources, document.settings.locale, probe);
  const consumed = resolveCalculationLimits().maxCellReads - probe.remaining("maxCellReads");
  expect(() => decodeDocumentPivotCalculations(document.results.pivots, document.pivotTables, document.pivotSources, document.settings.locale,
    budget({maxCellReads: consumed}))).toThrow("Calculation limit");
  expect(runtime.snapshot().document()).toEqual(document);
  expect(decode(document)).toEqual(document.results.pivots);
});
