import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, importWorkbookRuntime, loadWorkbookRuntime, type WorkbookImportDocument} from "../index";

it("calculates imported Pivot source captures without reading invalid live headers or refreshing changed values", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 12}, () => {});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 5},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}]}})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: ""}, {row: 1, col: 0, input: "99"}]})).toMatchObject({status: "committed"});
    const before = runtime.snapshot(), {results, ...authored} = before.document();
    const [id, capture] = Object.entries(results.pivots)[0];
    const capturedPivotSources: WorkbookImportDocument["capturedPivotSources"] = {[id]: capture.sourceSnapshot};
    const input = {authored, retainedPivots: {}, capturedPivotSources, evaluation: results.evaluation};
    const imported = importWorkbookRuntime(input, {}, () => {});
    if (imported.status !== "loaded") throw new Error(imported.message);
    try {
      const saved = imported.runtime.snapshot().document();
      expect(saved.results.pivots[id].result).toEqual(capture.result);
      expect(imported.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 99});
      expect(imported.runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value ?? null).toBeNull();
      const loaded = loadWorkbookRuntime(saved, {}, () => {});
      if (loaded.status !== "loaded") throw new Error(loaded.message);
      try {expect(loaded.runtime.snapshot().document()).toEqual(saved);} finally {loaded.runtime.dispose();}
      expect(await imported.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}]})).toMatchObject({status: "committed"});
      expect(await imported.runtime.execute({kind: "pivot.refresh", pivotIds: [id]})).toMatchObject({status: "committed"});
      expect(imported.runtime.snapshot().cell("sheet-1", {row: 1, col: 6})?.value).toEqual({kind: "number", value: 99});
    } finally {imported.runtime.dispose();}
    const getter = vi.fn();
    for (const change of [
      {capturedPivotSources: null}, {capturedPivotSources: {unknown: capture.sourceSnapshot}},
      {retainedPivots: results.pivots}, {rebuildPivots: [id]},
      {capturedPivotSources: {[id]: {...capture.sourceSnapshot, records: []}}},
      {capturedPivotSources: {[id]: {...capture.sourceSnapshot, source: {...capture.sourceSnapshot.source, id: "wrong"}}}},
      {capturedPivotSources: {[id]: {...capture.sourceSnapshot, source: {...capture.sourceSnapshot.source, revision: 999}}}},
      {capturedPivotSources: {get [id]() {return getter();}}},
    ]) expect(importWorkbookRuntime({...input, ...change}, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
    expect(getter).not.toHaveBeenCalled();
    expect(importWorkbookRuntime(input, {calculationLimits: {maxMaterializedCells: 1}}, () => {})).toMatchObject({status: "rejected", code: "calculationLimit"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
