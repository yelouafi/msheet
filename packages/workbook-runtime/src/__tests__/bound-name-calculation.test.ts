import {captureEvaluationClock} from "@msheet/core/temporal";
import { exportWorkbookDocument } from "../export-workbook-document";
import { loadWorkbookRuntime } from "../index";
import { expect, it } from "vitest";
import { prepareWorkbookCommand } from "../prepare-command";
import { decodeDocumentNameBindings } from "../features/document-name-bindings";
import { getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { createNameFormulaReader } from "../features/name-formula-reader";
import { expandNameDependencies } from "../features/name-dependencies";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { createFormulaEnvironment } from "../formula-environment";
import { prepareCalculatedState } from "../prepare-calculated-state";
import { prepareStructuralNameBindings } from "../features/structural-name-bindings";
import { AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import { createCommandBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { AuthoredCell, WorkbookState } from "../model/workbook";

const limits = resolveCalculationLimits();
const budget = () => createCommandBudget(limits);
const registry = createFormulaEnvironment([]);
async function fixture(local: boolean) {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Data"});
  await runtime.execute({kind: "name.setFormula", name: "Relative", sheetId: "sheet-2", baseCell: {row: 0, col: 0},
    refersTo: "=$B6", ...(local ? {scope: {kind: "worksheet" as const, sheetId: "sheet-2"}} : {})});
  for (const sheetId of ["sheet-1", "sheet-2"]) {
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 15, col: 1, input: "8"},
      {row: 16, col: 1, input: sheetId === "sheet-2" ? "99" : "4"},
      {row: 17, col: 1, input: "99"},
    ]});
  }
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 11, col: 0, input: local ? "=Data!Relative" : "=Relative"},
  ]});
  const original = runtime.read(), state = original.state;
  const [key, name] = Object.entries(state.document.namedRanges)[0];
  // The caller moved from row 10 to 11; the referenced worksheet did not move.
  const callers = Object.values(state.document.sheets);
  const formulaBindings = prepareStructuralNameBindings(name, callers, state.document.sheets["sheet-1"], "row",
    new AxisSplice("insert", 30, 5, 1), budget());
  const candidate = ownData({...state, document: {...state.document,
    namedRanges: {...state.document.namedRanges, [key]: {...name, formulaBindings}}}});
  return {runtime, original, candidate, key};
}
function settle(candidate: Immutable<WorkbookState>) {
  const result = prepareCalculatedState(candidate, {}, registry, limits, budget());
  if (result.status !== "prepared") throw Error(result.status);
  return ownData(result.state);
}
function value(state: Immutable<WorkbookState>) {
  return readStoredCell(state.calculation.cells["sheet-1"], 11, 0);
}
it.each([true, false])("calculates bound names with independent caller and reference sheets (local=%s)", async local => {
  const {runtime, original, candidate} = await fixture(local);
  const settled = settle(candidate);
  // Local: historical B16 stays B16 because Data did not move.
  // Workbook: both caller and its reference move, so the target remains B17.
  expect(value(settled)).toMatchObject({present: true, value: {value: {kind: "number", value: local ? 8 : 4}}});
  expect(runtime.read()).toBe(original);
});
it("invalidates a bound caller when its actual historical target changes", async () => {
  const {candidate} = await fixture(true);
  const settled = settle(candidate), sheet = settled.document.sheets["sheet-2"];
  const editor = new CellEditor<AuthoredCell>(sheet.cells);
  editor.set(15, 1, {content: {kind: "literal", input: "12", value: {kind: "number", value: 12}}});
  const edit = editor.finish();
  const next = ownData({...settled, document: {...settled.document, sheets: {...settled.document.sheets,
    [sheet.id]: {...sheet, cells: edit.cells}}}});
  const result = prepareCalculatedState(next, {[sheet.id]: edit.changes}, registry, limits, budget(), true);
  if (result.status !== "prepared") throw Error(result.status);
  expect(value(result.state)).toMatchObject({present: true, value: {value: {kind: "number", value: 12}}});
});
it("rejects missing caller coverage instead of publishing a formula error", async () => {
  const {candidate, key, runtime, original} = await fixture(true);
  const invalid = ownData({...candidate, document: {...candidate.document, namedRanges: {...candidate.document.namedRanges,
    [key]: {...candidate.document.namedRanges[key], formulaBindings: []}}}});
  expect(() => settle(invalid)).toThrow("Missing named-formula caller binding");
  expect(runtime.read()).toBe(original);
});

it("publishes zero for a named cell formula when the historical target is empty", async () => {
  const {candidate} = await fixture(true);
  const sheet = candidate.document.sheets["sheet-2"];
  const editor = new CellEditor<AuthoredCell>(sheet.cells);
  editor.delete(15, 1);
  const edit = editor.finish();
  const next = ownData({...candidate, document: {...candidate.document, sheets: {...candidate.document.sheets,
    [sheet.id]: {...sheet, cells: edit.cells}}}});
  const result = prepareCalculatedState(next, {[sheet.id]: edit.changes}, registry, limits, budget());
  if (result.status !== "prepared") throw Error(result.status);
  expect(value(result.state)).toMatchObject({present: true, value: {value: {kind: "number", value: 0}}});
});

it("orders bound dependencies using the nested name's evaluation sheet as its caller", async () => {
  const {candidate} = await fixture(true);
  const scope = {kind: "worksheet" as const, sheetId: "sheet-2"};
  const names = ownData({...candidate.document.namedRanges, [getNamedRangeStorageKey("Outer", scope)]: {
    name: "Outer", sheetId: "sheet-2", start: {row: 0, col: 0}, end: {row: 0, col: 0},
    scope, refersTo: "=Relative",
  }});
  const common = {
    names, location: {sheetId: "sheet-1", row: 11, col: 0},
    sheetIdForName: (name: string) => Object.values(candidate.document.sheets).find(sheet => sheet.name.toUpperCase() === name.toUpperCase())?.id,
    nameForSheetId: (id: string) => candidate.document.sheets[id]?.name,
    workbookName: null, registry, chargeExpansion: () => {}, nameFormulas: createNameFormulaReader(budget(), registry),
  };
  expect(expandNameDependencies({...common, references: [{name: "Relative", qualifier: "Data"}]}))
    .toEqual([{sheet: "Data", top: 15, bottom: 15, left: 1, right: 1}]);
  expect(expandNameDependencies({...common, references: [{name: "Outer", qualifier: "Data"}]}))
    .toEqual([{sheet: "Data", top: 16, bottom: 16, left: 1, right: 1}]);
  const sheet = candidate.document.sheets["sheet-1"];
  const editor = new CellEditor<AuthoredCell>(sheet.cells);
  editor.set(11, 0, {content: {kind: "formula", formula: "=Data!Outer"}});
  const edit = editor.finish();
  const next = ownData({...candidate, document: {...candidate.document, namedRanges: names,
    sheets: {...candidate.document.sheets, [sheet.id]: {...sheet, cells: edit.cells}}}});
  const result = prepareCalculatedState(next, {[sheet.id]: edit.changes}, registry, limits, budget());
  if (result.status !== "prepared") throw Error(result.status);
  expect(value(result.state)).toMatchObject({present: true, value: {value: {kind: "number", value: 99}}});
});

it("settles a formula at the historical target before reading its bound name", async () => {
  const {candidate} = await fixture(true);
  const sheet = candidate.document.sheets["sheet-2"];
  const editor = new CellEditor<AuthoredCell>(sheet.cells);
  editor.set(15, 1, {content: {kind: "formula", formula: "=2+3"}});
  const edit = editor.finish();
  const next = ownData({...candidate, document: {...candidate.document,
    sheets: {...candidate.document.sheets, [sheet.id]: {...sheet, cells: edit.cells}}}});
  const result = prepareCalculatedState(next, {[sheet.id]: edit.changes}, registry, limits, budget());
  if (result.status !== "prepared") throw Error(result.status);
  expect(value(result.state)).toMatchObject({present: true, value: {value: {kind: "number", value: 5}}});
});

it("grows bound caller coverage before evaluating a batched write beyond the grid", async () => {
  const {candidate, key, runtime, original} = await fixture(true);
  const result = prepareWorkbookCommand({...original, state: candidate}, {kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 39, col: 1, input: "12"}]},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 35, col: 0, input: "=Data!Relative"}]},
  ]}, registry, limits, captureEvaluationClock(new Date(0)), budget());
  if (result.status !== "prepared") throw Error(result.status);
  expect(readStoredCell(result.state.calculation.cells["sheet-1"], 35, 0))
    .toMatchObject({present: true, value: {value: {kind: "number", value: 12}}});
  const name = result.state.document.namedRanges[key];
  expect(decodeDocumentNameBindings(name.formulaBindings, name, result.state.document.sheets, budget())).toEqual(name.formulaBindings);
  expect(runtime.read()).toBe(original);
});

it.each(["format", "spill"] as const)("settles complete name coverage after %s growth", async kind => {
  const {candidate, key, original} = await fixture(true);
  const command = kind === "format"
    ? {kind: "cells.format" as const, sheetId: "sheet-1", writes: [{row: 35, col: 12, format: {bold: true}}]}
    : {kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 29, col: 2, input: "=Data!B1:B4"}]};
  const result = prepareWorkbookCommand({...original, state: candidate}, command, registry, limits, captureEvaluationClock(new Date(0)), budget());
  if (result.status !== "prepared") throw Error(result.status);
  expect(result.state.document.sheets["sheet-1"].gridRows).toBe(kind === "format" ? 36 : 33);
  const name = result.state.document.namedRanges[key];
  expect(decodeDocumentNameBindings(name.formulaBindings, name, result.state.document.sheets, budget())).toEqual(name.formulaBindings);
});

it.each([true, false])("authors new-sheet caller bindings from the current definition (local=%s)", async local => {
  const {candidate, key, original, runtime} = await fixture(local);
  const result = prepareWorkbookCommand({...original, state: candidate}, {kind: "workbook.batch", commands: [
    {kind: "sheet.rename", sheetId: "sheet-2", name: "Archive"},
    {kind: "sheet.create", name: "New"},
    {kind: "cells.write", sheetId: "sheet-3", writes: [
      {row: 16, col: 1, input: "64"}, {row: 11, col: 0, input: local ? "=Archive!Relative" : "=Relative"},
    ]},
  ]}, registry, limits, captureEvaluationClock(new Date(0)), budget());
  if (result.status !== "prepared") throw Error(JSON.stringify(result));
  expect(readStoredCell(result.state.calculation.cells["sheet-3"], 11, 0))
    .toMatchObject({present: true, value: {value: {kind: "number", value: local ? 99 : 64}}});
  expect(value(result.state)).toMatchObject({present: true, value: {value: {kind: "number", value: local ? 8 : 4}}});
  const name = result.state.document.namedRanges[key];
  expect(decodeDocumentNameBindings(name.formulaBindings, name, result.state.document.sheets, budget())).toEqual(name.formulaBindings);
  expect(runtime.read()).toBe(original);
});

it("persists named histories through load, rename, new-sheet creation and exact undo", async () => {
  const {candidate, key} = await fixture(true);
  const source = JSON.parse(JSON.stringify(exportWorkbookDocument(settle(candidate), budget())));
  const loaded = loadWorkbookRuntime(source, {}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  const runtime = loaded.runtime, before = runtime.snapshot();
  expect(before.cell("sheet-1", {row: 11, col: 0})?.value).toEqual({kind: "number", value: 8});
  const changed = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.rename", sheetId: "sheet-2", name: "Archive"},
    {kind: "sheet.create", name: "New"},
    {kind: "cells.write", sheetId: "sheet-3", writes: [{row: 11, col: 0, input: "=Archive!Relative"}]},
  ]});
  if (changed.status !== "committed") throw Error(JSON.stringify(changed));
  const persisted = runtime.snapshot().document();
  const reloaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(persisted)), {}, () => {});
  if (reloaded.status !== "loaded") throw Error(JSON.stringify(reloaded));
  expect(reloaded.runtime.snapshot().cell("sheet-1", {row: 11, col: 0})?.value).toEqual({kind: "number", value: 8});
  expect(reloaded.runtime.snapshot().cell("sheet-3", {row: 11, col: 0})?.value).toEqual({kind: "number", value: 99});
  expect(reloaded.runtime.snapshot().document().namedRanges[key]).toEqual(persisted.namedRanges[key]);
  expect((await runtime.restore(changed.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
});
it("rejects incomplete named caller histories at the public load boundary", async () => {
  const {candidate, key} = await fixture(true);
  const source = JSON.parse(JSON.stringify(exportWorkbookDocument(settle(candidate), budget())));
  source.namedRanges[key].formulaBindings.pop();
  expect(loadWorkbookRuntime(source, {}, () => {}).status).toBe("rejected");
});
it("validates writes using the same historical name value as cell calculation", async () => {
  const {candidate} = await fixture(true);
  const loaded = loadWorkbookRuntime(exportWorkbookDocument(settle(candidate), budget()), {}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  const runtime = loaded.runtime;
  const created = await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 11, col: 0}, end: {row: 11, col: 0}}],
    condition: {kind: "customFormula", formula: "=Data!Relative>50", formulaAnchor: {row: 11, col: 0}},
    allowBlank: false, invalidBehavior: "reject",
  }});
  expect(created.status).toBe("committed");
  const before = runtime.snapshot();
  expect(before.cell("sheet-1", {row: 11, col: 0})?.value).toEqual({kind: "number", value: 8});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 11, col: 0, input: "1"}]})).status).toBe("rejected");
  expect(runtime.snapshot().document()).toEqual(before.document());
});
it("formats cells using historical named values after public load and reload", async () => {
  const {candidate} = await fixture(true);
  const loaded = loadWorkbookRuntime(exportWorkbookDocument(settle(candidate), budget()), {}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  const runtime = loaded.runtime;
  const created = await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 11, col: 0}, end: {row: 11, col: 0}}],
    condition: {type: "formula", formula: "=Data!Relative<50"}, format: {bold: true},
  }});
  expect(created.status).toBe("committed");
  expect(runtime.snapshot().format("sheet-1", {row: 11, col: 0})).toMatchObject({format: {bold: true}});
  const reloaded = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
  if (reloaded.status !== "loaded") throw Error(JSON.stringify(reloaded));
  expect(reloaded.runtime.snapshot().format("sheet-1", {row: 11, col: 0})).toMatchObject({format: {bold: true}});
});

it("charges the binding reader's construction to every resolution of a name, not only the first", async () => {
  const {candidate, key} = await fixture(true);
  const defined = candidate.document.namedRanges[key];
  const spent = () => {
    const real = budget(), totals: Record<string, number> = {};
    return {totals, budget: {remaining: real.remaining, charge(limit: Parameters<typeof real.charge>[0], amount: number) { totals[limit] = (totals[limit] ?? 0) + amount; real.charge(limit, amount); }}};
  };
  const meter = spent(), reader = createNameFormulaReader(meter.budget, registry);
  const caller = {sheetId: "sheet-1", cell: {row: 11, col: 0}};
  reader.resolve(defined, caller);
  const first = {...meter.totals};
  reader.resolve(defined, caller);
  const second = Object.fromEntries(Object.entries(meter.totals).map(([limit, total]) => [limit, total - (first[limit] ?? 0)]));
  expect(second).toEqual(first);
  expect(Object.keys(first).length).toBeGreaterThan(1);
});
