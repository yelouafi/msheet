import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("runs the original minimal arithmetic workbook without optional function packs", async () => {
  const runtime = createWorkbookRuntime({rows: 5, cols: 5}, () => {}), sheetId = "sheet-1";
  try {
    for (const [col, input] of ["2", "3", "=A1+B1"].entries())
      expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col, input}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 5});
  } finally {runtime.dispose();}
});

it("keeps standard SUM unavailable until its optional function pack is composed in", async () => {
  for (const formulaFunctionPacks of [[], [aggregates]]) {
    const runtime = createWorkbookRuntime({rows: 5, cols: 5, formulaFunctionPacks}, () => {});
    try {
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=SUM(1,2)"}]})).status).toBe("committed");
      expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toMatchObject(formulaFunctionPacks.length
        ? {kind: "number", value: 3} : {kind: "error", type: "#NAME?"});
    } finally {runtime.dispose();}
  }
});

it("stores the original minimal conditional-format rule without standard evaluator packs", async () => {
  const runtime = createWorkbookRuntime({rows: 5, cols: 5}, () => {}), sheetId = "sheet-1";
  try {
    const definition = {ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}],
      condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bgColor: "#fce8e6"}} as const;
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition})).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).conditionalFormats).toEqual([
      {...definition, id: "rule-1", priority: 0, formulaAnchor: {row: 0, col: 0}},
    ]);
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    if (loaded.status !== "loaded") throw new Error("Expected pack-free rule reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("exposes detached public operations and keeps the old kernel parser private", () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    for (const name of ["snapshot", "execute", "submit", "restore", "subscribe", "subscribePendingCommands", "cancelPendingCommands", "dispose"] as const)
      expect(typeof runtime[name]).toBe("function");
    expect("parseCellInput" in runtime).toBe(false);
    const snapshot = runtime.snapshot;
    expect(snapshot().sheets).toHaveLength(1);
    expect(Object.isFrozen(runtime)).toBe(true);
  } finally {runtime.dispose();}
});
