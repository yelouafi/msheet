import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {runSequence} from "./helpers/differential-sequence";

const source = "sheet-1", report = "sheet-2", options = {rows: 30, cols: 15, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const write = (sheetId: string, row: number, col: number, input: string): WorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col, input}]});
it("keeps relative/absolute, cross-sheet, fill and axis references live through rename/history/reconstruction", async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result.status).toBe("committed"); return result;};
  try {
    await commit({kind: "sheet.create", name: "Report"});
    await commit(write(source, 0, 2, "2")); await commit(write(source, 0, 0, "=SEQUENCE(C1)"));
    await commit(write(source, 4, 0, "=SEQUENCE(3)"));
    await commit(write(report, 0, 0, "=SUM(Sheet1!A1#)+ROWS(Sheet1!$A$1#)"));
    await commit(write(report, 0, 1, "=SUM(Sheet1!A1#)"));
    await commit({kind: "range.fill", sheetId: report, range: {start: {row: 0, col: 1}, end: {row: 4, col: 1}}, options: {kind: "copy", direction: "down"}});
    expect(runtime.snapshot().cell(report, {row: 4, col: 1})).toMatchObject({input: "=SUM(Sheet1!A5#)", value: {kind: "number", value: 6}});
    await commit({kind: "range.fill", sheetId: report, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, options: {kind: "copy", direction: "down"}});
    expect(runtime.snapshot().cell(report, {row: 1, col: 0})?.input).toBe("=SUM(Sheet1!A2#)+ROWS(Sheet1!$A$1#)");
    await commit({kind: "range.copy", sourceSheetId: report, targetSheetId: report,
      sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: {row: 4, col: 3}});
    expect(runtime.snapshot().cell(report, {row: 4, col: 3})).toMatchObject({input: "=SUM(Sheet1!D5#)+ROWS(Sheet1!$A$1#)", value: {kind: "error", type: "#REF!"}});
    const before = runtime.snapshot().document();
    const renamed = await commit({kind: "sheet.rename", sheetId: source, name: "Spill Source"});
    expect(runtime.snapshot().cell(report, {row: 0, col: 0})).toMatchObject({input: "=SUM('Spill Source'!A1#)+ROWS('Spill Source'!$A$1#)", value: {kind: "number", value: 5}});
    if (renamed.status !== "committed") throw Error("Expected commit");
    const after = runtime.snapshot().document();
    await runtime.restore(renamed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(renamed.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    for (const axis of ["row", "column"] as const) {
      const prior = runtime.snapshot().document();
      const edited = await commit({kind: "sheet.spliceAxis", sheetId: source, axis, operation: "insert", index: 0, count: 1});
      const ref = axis === "row" ? "A2" : "B1", abs = axis === "row" ? "$A$2" : "$B$1";
      expect(runtime.snapshot().cell(report, {row: 0, col: 0})).toMatchObject({input: `=SUM('Spill Source'!${ref}#)+ROWS('Spill Source'!${abs}#)`, value: {kind: "number", value: 5}});
      if (edited.status !== "committed") throw Error("Expected commit");
      await runtime.restore(edited.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(prior);
    }
    const loaded = loadWorkbookRuntime(runtime.snapshot().document(), options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect((await loaded.runtime.execute(write(source, 0, 2, "3"))).status).toBe("committed");
      expect(loaded.runtime.snapshot().cell(report, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 9});
      expect((await loaded.runtime.execute({kind: "sheet.spliceAxis", sheetId: source, axis: "row", operation: "delete", index: 0, count: 1})).status).toBe("committed");
      expect(loaded.runtime.snapshot().cell(report, {row: 0, col: 0})?.value).toMatchObject({kind: "error", type: "#REF!"});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("keeps spill-reference cycles recoverable and stable under strict reconstruction", async () => {
  const steps = [write(source, 0, 0, "=SUM(C1#)"), write(source, 0, 2, "=A1+{1;2}"), write(source, 0, 0, "=SEQUENCE(2)")];
  const rejected: string[] = [];
  expect(await runSequence(steps, {rows: 30, cols: 15, sheets: 1, length: 0}, rejected)).toBeNull(); expect(rejected).toEqual([]);
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    for (const command of steps.slice(0, 2)) expect((await runtime.execute(command)).status).toBe("committed");
    expect([0, 2].map(col => runtime.snapshot().cell(source, {row: 0, col})?.value)).toEqual([{kind: "error", type: "#CYCLE!"}, {kind: "error", type: "#CYCLE!"}]);
    expect((await runtime.execute(steps[2])).status).toBe("committed");
    expect(runtime.snapshot().cell(source, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 3});
  } finally {runtime.dispose();}
});

it.each([10, 11])("meters the anchor plus consumed footprint with maxCellReads=%s", async maxCellReads => {
  const runtime = createWorkbookRuntime({...options, calculationLimits: {maxCellReads}}, () => {});
  try {
    for (const command of [write(source, 0, 2, "10"), write(source, 0, 0, "=SEQUENCE(C1)"), write(source, 0, 3, "=IFERROR(SUM(A1#),99)")]) expect((await runtime.execute(command)).status).toBe("committed");
    expect(runtime.snapshot().cell(source, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 1});
    // Reference identification no longer reads the operand cell redundantly:
    // one anchor read plus ten footprint reads requires eleven reads.
    expect(runtime.snapshot().cell(source, {row: 0, col: 3})?.value).toEqual(maxCellReads === 11
      ? {kind: "number", value: 55} : {kind: "error", type: "#CALC!"});
    expect((await runtime.execute(write(source, 0, 2, "2"))).status).toBe("committed");
    expect(runtime.snapshot().cell(source, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 3});
  } finally {runtime.dispose();}
});
