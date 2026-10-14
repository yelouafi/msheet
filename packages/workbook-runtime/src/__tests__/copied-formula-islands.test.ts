import {expect, it} from "vitest";
import {loadWorkbookRuntime} from "../index";
import {WorkbookRuntime} from "../WorkbookRuntime";

it("keeps separated copied formula islands exact through anchor edits, retained views, history and strict reload", async () => {
  const runtime = new WorkbookRuntime({rows: 1010, cols: 16}, error => {throw error;}), sheetId = "sheet-1";
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "10"}, {row: 0, col: 1, input: "100"}, {row: 1, col: 2, input: "3"}, {row: 2, col: 3, input: "30"},
      {row: 100, col: 4, input: "20"}, {row: 1, col: 6, input: "6"}, {row: 102, col: 3, input: "60"},
      {row: 1000, col: 8, input: "30"}, {row: 1, col: 10, input: "9"}, {row: 1002, col: 3, input: "90"},
      {row: 0, col: 4, input: "=A1+$B$1+C$2+$D3"},
    ]})).status).toBe("committed");
    const sourceRange = {start: {row: 0, col: 4}, end: {row: 0, col: 4}};
    expect((await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "range.copy", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange, targetStart: {row: 100, col: 8}},
      {kind: "range.copy", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange, targetStart: {row: 1000, col: 12}},
    ]})).status).toBe("committed");
    const locations = [{row: 0, col: 4}, {row: 100, col: 8}, {row: 1000, col: 12}], retained = runtime.snapshot();
    expect(locations.map(location => retained.cell(sheetId, location)?.input)).toEqual(["=A1+$B$1+C$2+$D3", "=E101+$B$1+G$2+$D103", "=I1001+$B$1+K$2+$D1003"]);
    expect(locations.map(location => retained.cell(sheetId, location)?.value)).toEqual([
      {kind: "number", value: 143}, {kind: "number", value: 186}, {kind: "number", value: 229},
    ]);
    const before = runtime.read().state, edited = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "200"}]});
    if (edited.status !== "committed") throw Error("Expected anchor edit");
    const after = runtime.read().state;
    expect(locations.map(location => runtime.snapshot().cell(sheetId, location)?.value)).toEqual([
      {kind: "number", value: 243}, {kind: "number", value: 286}, {kind: "number", value: 329},
    ]);
    expect(locations.map(location => retained.cell(sheetId, location)?.value)).toEqual([
      {kind: "number", value: 143}, {kind: "number", value: 186}, {kind: "number", value: 229},
    ]);
    await runtime.restore(edited.commit.history, "undo"); expect(runtime.read().state).toBe(before);
    await runtime.restore(edited.commit.history, "redo"); expect(runtime.read().state).toBe(after);
    const document = runtime.snapshot().document(), loaded = loadWorkbookRuntime(document, {resultAgreement: "strict"}, error => {throw error;});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
