import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1";
it("finds Go To Special cell predicates in a bounded range", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
  }
  const range = {start: {row: 0, col: 0}, end: {row: 1, col: 4}};
  try {
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "10"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=A1+5"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "=UNKNOWN()"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: '="hello"'}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "=A1>5"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "text"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "TRUE"}]});

    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const snapshot of [runtime.snapshot(), loaded.runtime.snapshot()]) {
        expect(snapshot.specialCellRanges(sheetId, [range], "blanks")).toEqual([
          { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
          { start: { row: 1, col: 3 }, end: { row: 1, col: 4 } },
        ]);
        expect(snapshot.specialCellRanges(sheetId, [range], "constants")).toEqual([
          { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
          { start: { row: 1, col: 1 }, end: { row: 1, col: 2 } },
        ]);
        expect(snapshot.specialCellRanges(sheetId, [range], "formulas")).toEqual([
          { start: { row: 0, col: 1 }, end: { row: 0, col: 4 } },
        ]);
        expect(snapshot.specialCellRanges(sheetId, [range], "errors")).toEqual([
          { start: { row: 0, col: 2 }, end: { row: 0, col: 2 } },
        ]);
        expect(snapshot.specialCellRanges(sheetId, [range], "constants", { valueTypes: ["numbers"] })).toEqual([
          { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
        ]);
        expect(snapshot.specialCellRanges(sheetId, [range], "constants", { valueTypes: ["text"] })).toEqual([
          { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
        ]);
        expect(snapshot.specialCellRanges(sheetId, [range], "constants", { valueTypes: ["logicals"] })).toEqual([
          { start: { row: 1, col: 2 }, end: { row: 1, col: 2 } },
        ]);
        expect(snapshot.specialCellRanges(sheetId, [range], "formulas", { valueTypes: ["errors"] })).toEqual([
          { start: { row: 0, col: 2 }, end: { row: 0, col: 2 } },
        ]);
        expect(snapshot.specialCellRanges(sheetId, [range], "formulas", { valueTypes: ["text", "logicals"] })).toEqual([
          { start: { row: 0, col: 3 }, end: { row: 0, col: 4 } },
        ]);
      }
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("finds and coalesces data-validation coverage in a bounded range", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
  }
  try {
    await commit({kind: "dataValidation.create", sheetId, definition: {ranges: [
      {start: {row: 1, col: 1}, end: {row: 2, col: 1}},
      {start: {row: 1, col: 2}, end: {row: 2, col: 2}},
    ], condition: {kind: "list", source: {kind: "literal", values: ["North", "South"]}}, allowBlank: true, invalidBehavior: "reject"}});
    await commit({kind: "dataValidation.create", sheetId, definition: {ranges: [
      {start: {row: 1, col: 4}, end: {row: 2, col: 4}},
    ], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject"}});
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const snapshot of [runtime.snapshot(), loaded.runtime.snapshot()]) {
        expect(snapshot.specialCellRanges(sheetId, [{start: {row: 0, col: 2}, end: {row: 3, col: 4}}], "dataValidation")).toEqual([
          {start: {row: 1, col: 2}, end: {row: 2, col: 2}},
          {start: {row: 1, col: 4}, end: {row: 2, col: 4}},
        ]);
        expect(snapshot.usedRange(sheetId)).toEqual({start: {row: 1, col: 1}, end: {row: 2, col: 4}});
      }
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
