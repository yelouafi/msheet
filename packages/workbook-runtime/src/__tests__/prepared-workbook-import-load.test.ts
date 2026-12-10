import {readSheetFilteredRows} from "../read-sheet-filtered-rows";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, importWorkbookRuntime, prepareWorkbookImportLoad, preparedWorkbookLoadDocument,
  preparedWorkbookLoadReader, loadPreparedWorkbookRuntime, type WorkbookCommand} from "../index";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const onError = (error: unknown) => {throw error;};
it("prepares and adopts the same import as importWorkbookRuntime, including volatile closure, spills, names and filters", async () => {
  const source = createWorkbookRuntime({...options, rows: 20, cols: 10}, onError);
  try {
    for (const command of [
      {kind: "cells.write", sheetId: "sheet-1", writes: [
        {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
        {row: 0, col: 2, input: "=SEQUENCE(2)"}, {row: 0, col: 4, input: "=NOW()"},
        {row: 1, col: 4, input: "=E1+1"}, {row: 2, col: 4, input: "=RAND()"},
        {row: 4, col: 0, input: "=SUBTOTAL(109,A2:A3)"},
      ]},
      {kind: "name.setFormula", sheetId: "sheet-1", name: "AmountTotal", scope: {kind: "workbook"}, baseCell: {row: 0, col: 0}, refersTo: "=SUM(A2:A3)"},
      {kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}},
        hasHeaders: true, criteria: {0: {type: "greaterThan", value: 5}}},
    ] satisfies WorkbookCommand[]) expect((await source.execute(command)).status).toBe("committed");
    const {results, ...authored} = source.snapshot().document();
    const input = {authored, retainedPivots: {}, evaluation: {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42}};
    const prepared = prepareWorkbookImportLoad(input, options), imported = importWorkbookRuntime(input, options, onError);
    if (prepared.status !== "prepared" || imported.status !== "loaded") throw Error("Expected import");
    const reader = preparedWorkbookLoadReader(prepared.prepared), document = preparedWorkbookLoadDocument(prepared.prepared);
    expect(document.sheetOrder).toEqual(["sheet-1"]);
    expect(readSheetFilteredRows(document, "sheet-1")).toEqual({1: true});
    expect(document.results.cells["sheet-1"]).toHaveLength(9);
    expect(document.results.cells["sheet-1"]).toContainEqual({row: 4, col: 0, data: {value: {kind: "number", value: 9}}});
    expect(reader.volatileDependentFormulas()).toEqual([
      {sheetId: "sheet-1", row: 0, col: 4}, {sheetId: "sheet-1", row: 1, col: 4}, {sheetId: "sheet-1", row: 2, col: 4},
    ]);
    const adopted = loadPreparedWorkbookRuntime(prepared.prepared, {}, onError);
    if (adopted.status !== "loaded") throw Error(adopted.message);
    try {
      expect(adopted.runtime.snapshot().document()).toEqual(imported.runtime.snapshot().document());
      expect(adopted.runtime.snapshot().document()).toEqual(document);
      expect(adopted.runtime.snapshot().revision).toBe(0);
      expect(adopted.report).toEqual({changedCells: 0, changedPivots: 0, droppedClaimCells: 0, resourceErrors: 0, samples: [], semanticsChanged: false, savedSemantics: 5});
      expect(() => loadPreparedWorkbookRuntime(prepared.prepared, {}, onError)).toThrow("unused prepared workbook load");
      expect(() => preparedWorkbookLoadDocument(prepared.prepared)).toThrow("unused prepared workbook load");
      expect(reader.volatileDependentFormulas()).toHaveLength(3);
      expect(Object.keys(results.pivots)).toEqual([]);
    } finally {adopted.runtime.dispose(); imported.runtime.dispose();}
  } finally {source.dispose();}
});

it("rejects an import whose recalculated results disagree with its strict reconstruction, even with recompute requested", async () => {
  let value = 0;
  const unstable = {formulaFunctionPacks: [{functions: [{id: "unstable", canonicalName: "UNSTABLE", category: "test",
    impl: () => ({kind: "number" as const, value: ++value})}]}]};
  const source = createWorkbookRuntime(unstable, onError);
  try {
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=UNSTABLE()"}]})).status).toBe("committed");
    const {results, ...authored} = source.snapshot().document();
    const input = {authored, retainedPivots: {}, evaluation: results.evaluation};
    expect(prepareWorkbookImportLoad(input, {...unstable, resultAgreement: "recompute"})).toMatchObject({status: "rejected", code: "invalidDocument"});
    expect(importWorkbookRuntime(input, unstable, onError)).toMatchObject({status: "rejected", code: "invalidDocument"});
    await expect(prepareWorkbookImportLoad(input, {...unstable, resultAgreement: "recompute"}, {async yieldControl() {}}))
      .resolves.toMatchObject({status: "rejected", code: "invalidDocument"});
  } finally {source.dispose();}
});

it("yielded multi-sheet import matches synchronous preparation and publishes the same strict results", async () => {
  const source = createWorkbookRuntime({...options, rows: 2100, cols: 3}, onError);
  try {
    expect((await source.execute({kind: "sheet.create", name: "Second"})).status).toBe("committed");
    expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes:
      Array.from({length: 2050}, (_, row) => ({row, col: 0, input: "=3+4"}))})).status).toBe("committed");
    const {results: _results, ...authored} = source.snapshot().document();
    const input = {authored, retainedPivots: {}, evaluation: {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42}};
    const before = source.snapshot(), phases: string[] = [], yielded: string[] = [];
    let phase = "";
    const sync = prepareWorkbookImportLoad(input, options);
    const asyncLoad = await prepareWorkbookImportLoad(input, options, {
      onProgress(value) {phase = value; phases.push(value);}, async yieldControl() {yielded.push(phase);},
    });
    if (sync.status !== "prepared" || asyncLoad.status !== "prepared") throw Error("Expected preparation");
    expect(phases).toEqual(["decodeAuthored", "formulaCalculation", "exportDocument", "reconstructResults", "formulaCalculation", "reconstructResults"]);
    expect([...new Set(yielded)]).toEqual(["decodeAuthored", "formulaCalculation", "exportDocument", "reconstructResults"]);
    expect(yielded.filter(value => value === "decodeAuthored").length).toBeGreaterThan(2);
    expect(asyncLoad.report).toEqual(sync.report);
    expect(preparedWorkbookLoadDocument(asyncLoad.prepared)).toEqual(preparedWorkbookLoadDocument(sync.prepared));
    const loaded = loadPreparedWorkbookRuntime(asyncLoad.prepared, {}, onError);
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().document().sheetOrder).toEqual(["sheet-1", "sheet-2"]);
      expect(loaded.runtime.snapshot().document().results.cells["sheet-1"]).toHaveLength(2050);
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 2049, col: 0})?.value).toEqual({kind: "number", value: 7});
    } finally {loaded.runtime.dispose();}
    expect(source.snapshot()).toBe(before);
  } finally {source.dispose();}
});

it.each(["decodeAuthored", "formulaCalculation", "exportDocument", "reconstructResults"])("propagates cancellation from %s without changing the source or yielding a capability", async target => {
  class Cancelled extends Error {}
  const source = createWorkbookRuntime(options, onError);
  try {
    const before = source.snapshot(), {results: _results, ...authored} = before.document();
    const input = {authored, retainedPivots: {}, evaluation: {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42}}, error = new Cancelled("cancel");
    let phase = "", complete: unknown = null;
    await expect(prepareWorkbookImportLoad(input, options, {onProgress(value) {phase = value;}, async yieldControl() {
      if (phase === target) throw error;
    }}).then(value => {complete = value;})).rejects.toBe(error);
    expect(complete).toBeNull(); expect(source.snapshot()).toBe(before);
    expect(prepareWorkbookImportLoad(input, options).status).toBe("prepared");
  } finally {source.dispose();}
});
