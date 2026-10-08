import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, loadWorkbookSession, type WorkbookSessionCommand} from "../runtime";
import {createPivotRangeSource} from "@msheet/pivot";
const sheetId = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const kinds = ["table column", "table total", "Pivot source", "chart source", "partial table", "partial filter"] as const;
it.each(kinds.flatMap(kind => [false, true].map(cross => ({kind, cross}))))("rejects the original $kind partial move (cross-sheet: $cross)", async ({kind, cross}) => {
  let s = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
  const execute = async (command: WorkbookSessionCommand) => expect(await s.execute(command)).toMatchObject({status: "committed"});
  try {
    await execute({kind: "sheet.rename", sheetId, name: "Inputs"}); await s.pasteText("10\t20\n30\t40");
    if (cross) await s.createSheet("Report"); const target = s.snapshot().activeSheetId;
    if (kind === "table column" || kind === "table total") {
      await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 6, input: "Label"}, {row: 0, col: 7, input: kind === "table column" ? "Derived" : "Total"}, {row: 1, col: 6, input: "One"}, ...(kind === "table total" ? [{row: 1, col: 7, input: "1"}] : [])]});
      await execute({kind: "table.create", sheetId, ...range(0, 6, kind === "table column" ? 2 : 1, 7)});
      const table = Object.values(s.snapshot().workbook.tables)[0];
      if (kind === "table column") await execute({kind: "table.setColumnFormula", tableId: table.id, columnId: table.columns[1].id, formula: "=SUM(A1:C2)", overridePolicy: "replace"});
      else {
        const document = JSON.parse(JSON.stringify(s.snapshot().workbook.document()));
        document.tables[table.id].columns[1].total = {function: "sum", customFormula: "=SUM(A1:C2)"};
        const loaded = loadWorkbookSession(document, {}, error => {throw error;});
        expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
        s.dispose(); s = loaded.session;
      }
      expect(s.snapshot().workbook.tables[table.id].columns[1]).toMatchObject(kind === "table column" ? {calculatedFormula: "=SUM(A1:C2)"} : {total: {function: "sum", customFormula: "=SUM(A1:C2)"}});
    } else if (kind === "chart source") {
      await execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0, anchor: {cell: {row: 6, col: 6}, offsetX: 0, offsetY: 0, width: 420, height: 260}, chart: {type: "column", source: {kind: "range", orientation: "columns", sheetId, range: range(0, 0, 1, 2)}}}});
    } else {
      await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "Extra"}, {row: 1, col: 2, input: "50"}, ...(kind === "Pivot source" ? [] : [{row: 2, col: 0, input: "60"}, {row: 2, col: 1, input: "70"}, {row: 2, col: 2, input: "80"}])]});
      if (kind === "Pivot source") {
        const document = JSON.parse(JSON.stringify(s.snapshot().workbook.document()));
        document.pivotSources["partial-source"] = createPivotRangeSource({id: "partial-source", sheetId, range: range(0, 0, 1, 2)});
        const loaded = loadWorkbookSession(document, {}, error => {throw error;});
        expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
        s.dispose(); s = loaded.session;
        expect(s.snapshot().workbook.document().pivotSources["partial-source"]).toMatchObject({range: range(0, 0, 1, 2)});
      } else if (kind === "partial table") {
        await execute({kind: "table.create", sheetId, ...range(0, 0, 2, 2), name: "PartiallyCutTable"});
        const table = Object.values(s.snapshot().workbook.tables)[0];
        await execute({kind: "filter.set", target: {kind: "table", sheetId, tableId: table.id}, criteria: {0: {type: "equals", value: "30"}}});
        expect(s.snapshot().workbook.tables[table.id].filter?.criteria[0]).toEqual({type: "equals", value: "30"});
      } else {
        await execute({kind: "filter.set", target: {kind: "range", sheetId}, range: range(0, 0, 2, 2), criteria: {0: {type: "equals", value: "30"}}});
        expect(s.snapshot().workbook.sheet(sheetId).filters.default).toMatchObject({criteria: {0: {type: "equals", value: "30"}}});
      }
    }
    s.activateSheet(sheetId); s.goTo("A1:B2"); expect(s.cutSelection()).toMatchObject({status: "cut"}); s.activateSheet(target); s.goTo("D4");
    const before = s.snapshot(); const publications: unknown[] = []; const unsubscribe = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) publications.push(snapshot.workbook);});
    try {expect(await s.pasteClipboard()).toMatchObject({status: "rejected", code: "invalidRangeMove"});} finally {unsubscribe();}
    expect(s.snapshot()).toBe(before); expect(publications).toEqual([]); expect(s.snapshot().clipboard?.mode).toBe("cut");
    expect(s.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("10");
    expect(s.snapshot().workbook.cell(target, {row: 3, col: 3})).toBeUndefined();
  } finally {s.dispose();}
});
