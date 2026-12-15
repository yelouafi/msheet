import {expect, it} from "vitest";
import {createWorkbookRuntime, type WorkbookSnapshot} from "../index";

it.each([" 0.00 ", "0.00_ ", "#,##0.00_ ;[Red]\\-#,##0.00\\ "])(
  "preserves authored number-format source %j through published snapshots, editing and exact history", async displayFormat => {
    const runtime = createWorkbookRuntime({}, error => {throw error;}), sheetId = "sheet-1";
    const assertCells = (snapshot: WorkbookSnapshot, input: string, value: number, formulaValue: number, formatted: boolean) => {
      expect(snapshot.document().sheets[sheetId].cells).toHaveLength(2);
      expect(snapshot.cell(sheetId, {row: 0, col: 0})).toMatchObject({input, value: {kind: "number", value}});
      expect(snapshot.cell(sheetId, {row: 0, col: 1})).toMatchObject({input: "=A1*2", value: {kind: "number", value: formulaValue}});
      for (const col of [0, 1]) expect(snapshot.cell(sheetId, {row: 0, col})?.format)
        .toEqual(formatted ? {displayFormat} : undefined);
    };
    try {
      expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
        {row: 0, col: 0, input: "12.5"}, {row: 0, col: 1, input: "=A1*2"},
      ]})).toMatchObject({status: "committed"});
      const before = runtime.snapshot();
      const format = await runtime.execute({kind: "cells.format", sheetId,
        writes: [0, 1].map(col => ({row: 0, col, format: {displayFormat}}))});
      expect(format.status).toBe("committed");
      if (format.status !== "committed") throw Error("Expected format commit");
      const formatted = runtime.snapshot();
      assertCells(formatted, "12.5", 12.5, 25, true);
      expect(await runtime.restore(format.commit.history, "undo")).toMatchObject({status: "committed"});
      assertCells(runtime.snapshot(), "12.5", 12.5, 25, false);
      expect(runtime.snapshot().document()).toEqual(before.document());
      expect(await runtime.restore(format.commit.history, "redo")).toMatchObject({status: "committed"});
      assertCells(runtime.snapshot(), "12.5", 12.5, 25, true);
      expect(runtime.snapshot().document()).toEqual(formatted.document());
      const edit = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "20"}]});
      expect(edit.status).toBe("committed");
      if (edit.status !== "committed") throw Error("Expected edit commit");
      assertCells(runtime.snapshot(), "20", 20, 40, true);
      expect(await runtime.restore(edit.commit.history, "undo")).toMatchObject({status: "committed"});
      assertCells(runtime.snapshot(), "12.5", 12.5, 25, true);
      expect(runtime.snapshot().document()).toEqual(formatted.document());
      expect(await runtime.restore(edit.commit.history, "redo")).toMatchObject({status: "committed"});
      assertCells(runtime.snapshot(), "20", 20, 40, true);
      assertCells(before, "12.5", 12.5, 25, false);
      assertCells(formatted, "12.5", 12.5, 25, true);
    } finally {runtime.dispose();}
  },
);
