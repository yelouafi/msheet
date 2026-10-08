import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {readStoredCell} from "../internal/cell-store";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
it("updates bulk literals and their dependent formulas while retiring replaced formula dependencies", async () => {
  const runtime = new WorkbookRuntime({rows: 512, cols: 4}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      ...Array.from({length: 512}, (_, row) => ({row, col: 0, input: String(row + 1)})),
      {row: 0, col: 1, input: "=A1+A512"}, {row: 0, col: 2, input: "=B1*2"},
    ]})).status).toBe("committed");
    const before = runtime.snapshot().document();
    const changed = await runtime.execute({kind: "cells.write", sheetId, writes: [
      ...Array.from({length: 512}, (_, row) => ({row, col: 0, input: String(row + 2)})),
      {row: 0, col: 1, input: "7"},
    ]});
    expect(changed.status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 14});
    expect(runtime.snapshot().cell(sheetId, {row: 511, col: 0})?.value).toEqual({kind: "number", value: 513});
    const after = runtime.snapshot().document();
    if (changed.status !== "committed") throw Error("Expected commit");
    expect((await runtime.restore(changed.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(changed.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    const retained = runtime.snapshot().cell(sheetId, {row: 0, col: 2});
    const stored = readStoredCell(runtime.read().state.calculation.cells[sheetId], 0, 2);
    if (!stored.present) throw Error("Missing dependent result");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "999"}]})).status).toBe("committed");
    // Public cell reads are projections; identity belongs to canonical storage.
    const current = readStoredCell(runtime.read().state.calculation.cells[sheetId], 0, 2);
    expect(current.present && current.value).toBe(stored.value);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})).toEqual(retained);
    const document = runtime.snapshot().document();
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {
      try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
    }
  } finally {runtime.dispose();}
});
it("invalidates transitive readers of changed literals without requiring a changed formula", async () => {
  const runtime = createWorkbookRuntime({rows: 512, cols: 3}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "1"}, {row: 511, col: 0, input: "2"},
      {row: 0, col: 1, input: "=A1+A512"}, {row: 0, col: 2, input: "=B1*2"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId,
      writes: Array.from({length: 512}, (_, row) => ({row, col: 0, input: String(row + 1)}))})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 513});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 1026});
    expect((await runtime.execute({kind: "cells.clearContent", sheetId,
      ranges: [{start: {row: 0, col: 0}, end: {row: 511, col: 0}}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 0});
  } finally {runtime.dispose();}
});

it("keeps unrelated metadata-only cells out of a first literal edit's projection", async () => {
  const runtime = createWorkbookRuntime({rows: 512, cols: 3}, () => {});
  try {
    await runtime.execute({kind: "cells.format", sheetId, writes: Array.from({length: 512}, (_, row) => ({row, col: 0, format: {bold: true}}))});
    expect(runtime.snapshot().document().results.cells[sheetId]).toHaveLength(0);
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "first value"}]})).status).toBe("committed");
    const document = runtime.snapshot().document();
    expect(document.results.cells[sheetId]).toHaveLength(1);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}}
  } finally {runtime.dispose();}
});
