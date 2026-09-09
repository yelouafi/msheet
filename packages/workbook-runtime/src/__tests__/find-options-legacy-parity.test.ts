import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1";
it("finds cells by formula text or displayed value with Excel options", async () => {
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
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Sales"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "salesforce"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "SALES"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "=SUM(2,3)"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "5"}]});

    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const snapshot of [runtime.snapshot(), loaded.runtime.snapshot()]) {
        expect(snapshot.findCells({
          sheetId,
          query: "sum",
          lookIn: "formulas",
        }).map((match) => match.address)).toEqual(["A2"]);

        expect(snapshot.findCells({
          sheetId,
          query: "5",
          lookIn: "values",
          matchEntireCell: true,
        }).map((match) => match.address)).toEqual(["A2", "B2"]);

        expect(snapshot.findCells({
          sheetId,
          query: "sales",
          matchCase: true,
        }).map((match) => match.address)).toEqual(["B1"]);

        expect(snapshot.findCells({
          sheetId,
          query: "sales",
          matchEntireCell: true,
        }).map((match) => match.address)).toEqual(["A1", "C1"]);

        expect(snapshot.findCells({
          sheetId,
          query: "sales",
          range: { start: { row: 0, col: 1 }, end: { row: 0, col: 2 } },
        }).map((match) => match.address)).toEqual(["B1", "C1"]);
      }
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it("uses Excel wildcard rules for Find queries", async () => {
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
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "sat"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "set"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "started"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "s*d"}]});

    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const snapshot of [runtime.snapshot(), loaded.runtime.snapshot()]) {
        expect(snapshot.findCells({
          sheetId,
          query: "s?t",
          matchEntireCell: true,
        }).map((match) => match.address)).toEqual(["A1", "B1"]);

        expect(snapshot.findCells({
          sheetId,
          query: "s*d",
          matchEntireCell: true,
        }).map((match) => match.address)).toEqual(["C1", "D1"]);

        expect(snapshot.findCells({
          sheetId,
          query: "s~*d",
          matchEntireCell: true,
        }).map((match) => match.address)).toEqual(["D1"]);
      }
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
