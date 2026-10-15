import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentCalculatedPivot } from "../features/document-calculated-pivot";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { computePivotOutput, computePivotTabularLayout, normalizePivotDefinition } from "@msheet/pivot";
import { numberBackend } from "@msheet/core/numeric";
import { storeDomainData } from "../model/domain-data";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));

it("derives grouped presentation from retained locale-specific fields", () => {
  const fields = [{id: "date", name: "Date", kind: "date" as const, sourceColumn: 0}];
  const records = [{date: numberBackend.fromNumber(45000)}, {date: numberBackend.fromNumber(45031)}];
  const source = {id: "source", kind: "range" as const, revision: 1, refreshPolicy: "manual" as const,
    sheetId: "retired", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["date"]};
  const definition = normalizePivotDefinition({rowFieldIds: ["date"], columnFieldIds: [], filters: [],
    dateGroupings: [{fieldId: "date", levels: ["year", "month"]}],
    measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count"}]});
  const output = computePivotOutput({fields, records, locale: "fr-FR", definition});
  const saved = storeDomainData({...output, definitionSnapshot: definition, locale: "fr-FR", layout: computePivotTabularLayout(output), sourceRevision: 1, resultRevision: 3,
    sourceSnapshot: {source, sheetId: "retired", fields, records, sourceRows: [1, 2], headerRow: 0,
      dataRange: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}}});
  expect(decodeDocumentCalculatedPivot(JSON.parse(JSON.stringify(saved)), source, budget())).toEqual(saved);
});
async function fixture() {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "North"}, {row: 1, col: 1, input: "3"},
    {row: 2, col: 0, input: "South"}, {row: 2, col: 1, input: "4"},
  ]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  return runtime;
}

it("assembles an exported calculation and preserves an older manual capture", async () => {
  const runtime = await fixture(), before = runtime.snapshot().document();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "99"}]});
  const document = runtime.snapshot().document(), saved = document.results.pivots["pivot-1"];
  const source = document.pivotSources[document.pivotTables["pivot-1"].sourceId];
  expect(source.revision).toBeGreaterThan(saved.sourceRevision);
  const input = JSON.parse(JSON.stringify(saved));
  const decoded = decodeDocumentCalculatedPivot(input, source, budget());
  expect(decoded).toEqual(before.results.pivots["pivot-1"]);
  input.sourceSnapshot.records[0].amount.value = 100;
  input.layout.cells[0].value = "Changed";
  expect(decoded.sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 3});
  expect(decoded.layout.cells[0].value).not.toBe("Changed");
  expect(Object.isFrozen(decoded)).toBe(true);
});

it("rejects inconsistent revisions and cross-owner captures", async () => {
  const document = (await fixture()).snapshot().document(), saved = document.results.pivots["pivot-1"];
  const source = document.pivotSources[document.pivotTables["pivot-1"].sourceId];
  for (const patch of [{sourceRevision: 0}, {resultRevision: 0}, {resultRevision: 1.5},
    {sourceRevision: saved.sourceRevision + 1}, {sourceSnapshot: {...saved.sourceSnapshot, source: {...saved.sourceSnapshot.source, id: "other"}}}]) {
    expect(() => decodeDocumentCalculatedPivot({...saved, ...patch}, source, budget())).toThrow(TypeError);
  }
  expect(() => decodeDocumentCalculatedPivot(saved, {...source, revision: 0}, budget())).toThrow(TypeError);
});

it("rejects cross-part field, count and presentation mismatches", async () => {
  const document = (await fixture()).snapshot().document(), saved = document.results.pivots["pivot-1"];
  const source = document.pivotSources[document.pivotTables["pivot-1"].sourceId];
  for (const mutate of [
    (input: any) => {input.definition.measures[0].sourceFieldId = "missing"; input.result.measures[0].sourceFieldId = "missing";},
    (input: any) => {input.fields.pop();},
    (input: any) => {input.sourceMembers[0].count++;},
    (input: any) => {input.result.sourceRecordCount++;},
    (input: any) => {input.layout.width++;},
  ]) {
    const input = JSON.parse(JSON.stringify(saved)); mutate(input);
    expect(() => decodeDocumentCalculatedPivot(input, source, budget())).toThrow();
  }
});

it("rejects late accessors and exhausted shared budgets without altering the saved version", async () => {
  const runtime = await fixture(), document = runtime.snapshot().document(), saved = document.results.pivots["pivot-1"];
  const source = document.pivotSources[document.pivotTables["pivot-1"].sourceId];
  const input = JSON.parse(JSON.stringify(saved)), getter = vi.fn(() => 1);
  Object.defineProperty(input.layout, "width", {get: getter});
  expect(() => decodeDocumentCalculatedPivot(input, source, budget())).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  for (const options of [{maxMaterializedCells: 1}, {maxCellReads: 1}]) {
    expect(() => decodeDocumentCalculatedPivot(saved, source, budget(options))).toThrow("Calculation limit");
  }
  expect(runtime.snapshot().document()).toEqual(document);
  expect(decodeDocumentCalculatedPivot(saved, source, budget())).toEqual(saved);
});


it("rejects plausible aggregates and member catalogs that disagree with captured records", async () => {
  const document = (await fixture()).snapshot().document(), saved = document.results.pivots["pivot-1"];
  const source = document.pivotSources[document.pivotTables["pivot-1"].sourceId];
  for (const mutate of [
    (input: any) => {input.result.cells.find((cell: any) => cell.value?.kind === "number").value.value += 10;},
    (input: any) => {input.sourceMembers.find((member: any) => member.fieldId === "region").value = "Forged";},
    (input: any) => {input.sourceSnapshot.records[0].amount.value = 99;},
    (input: any) => {input.definitionSnapshot.measures[0].summarizeBy = "count";},
    (input: any) => {input.result.cells.pop();},
  ]) {
    const input = JSON.parse(JSON.stringify(saved)); mutate(input);
    // A self-consistent saved layout must not legitimize a false aggregate.
    input.layout = storeDomainData(computePivotTabularLayout(input));
    expect(() => decodeDocumentCalculatedPivot(input, source, budget())).toThrow();
  }
});

it("requires explicit valid historical calculation inputs", async () => {
  const document = (await fixture()).snapshot().document(), saved = document.results.pivots["pivot-1"];
  const source = document.pivotSources[document.pivotTables["pivot-1"].sourceId];
  for (const patch of [{locale: undefined}, {locale: ""}, {locale: "invalid_locale"}, {locale: []}, {definitionSnapshot: undefined}]) {
    expect(() => decodeDocumentCalculatedPivot({...saved, ...patch}, source, budget())).toThrow(TypeError);
  }
});


it("uses the captured locale for label filtering, not the host locale", () => {
  const fields = [{id: "word", name: "Word", kind: "text" as const, sourceColumn: 0}];
  const records = [{word: "I"}, {word: "i"}];
  const source = {id: "source", kind: "range" as const, revision: 1, refreshPolicy: "manual" as const,
    sheetId: "retired", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["word"]};
  const definition = normalizePivotDefinition({rowFieldIds: ["word"], columnFieldIds: [],
    filters: [{id: "label", fieldId: "word", kind: "label", operator: "equals", value: "I"}],
    measures: [{id: "count", sourceFieldId: "word", caption: "Count", summarizeBy: "count"}]});
  const output = computePivotOutput({fields, records, definition, locale: "tr-TR"});
  expect(output.result.includedRecordCount).toBe(1);
  expect(computePivotOutput({fields, records, definition, locale: "en-US"}).result.includedRecordCount).toBe(2);
  const saved = storeDomainData({...output, definitionSnapshot: definition, locale: "tr-TR", layout: computePivotTabularLayout(output), sourceRevision: 1, resultRevision: 1,
    sourceSnapshot: {source, sheetId: "retired", fields, records, sourceRows: [1, 2], headerRow: 0,
      dataRange: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}}});
  expect(decodeDocumentCalculatedPivot(JSON.parse(JSON.stringify(saved)), source, budget())).toEqual(saved);
  expect(() => decodeDocumentCalculatedPivot({...saved, locale: "en-US"}, source, budget())).toThrow();
});


it("reconstructs retained Pivot inputs directly and refuses removed output fields", async () => {
  const runtime = await fixture();
  try {
    const document = runtime.snapshot().document(), saved = document.results.pivots["pivot-1"];
    const source = document.pivotSources[document.pivotTables["pivot-1"].sourceId];
    const {sourceSnapshot, definitionSnapshot, locale, sourceRevision, resultRevision} = saved;
    const inputs = {sourceSnapshot, definitionSnapshot, locale, sourceRevision, resultRevision};
    expect(decodeDocumentCalculatedPivot(inputs, source, budget(), numberBackend, undefined, true)).toEqual(saved);
    expect(() => decodeDocumentCalculatedPivot({...inputs, result: saved.result}, source, budget(), numberBackend, undefined, true)).toThrow(TypeError);
  } finally {runtime.dispose();}
});
