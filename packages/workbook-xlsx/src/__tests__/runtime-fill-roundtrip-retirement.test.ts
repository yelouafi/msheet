import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {getCellBorderStyle} from "@msheet/core/borders";
import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
it("round-trips current session fill formulas, formatting, borders and boolean validation", async () => {
  const session = createWorkbookSession({rows: 24, cols: 14}, error => {throw error;}), id = "sheet-1";
  try {
    await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 8, col: 0, input: "=B9*2"}, ...[3, 4, 5].map((value, i) => ({row: 8 + i, col: 1, input: String(value)})), {row: 8, col: 3, input: "TRUE"}]});
    const range = {start: {row: 8, col: 0}, end: {row: 8, col: 0}};
    await session.execute({kind: "cells.formatRanges", sheetId: id, ranges: [range], format: {bgColor: "#fef3c7", bold: true}});
    await session.execute({kind: "cells.borders", sheetId: id, writes: [{row: 8, col: 0, side: "top", style: {color: "#dc2626", lineStyle: "solid", width: 3}}]});
    await session.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: {row: 8, col: 3}, end: {row: 8, col: 3}}], condition: {kind: "boolean"}, presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject"}});
    for (const col of [0, 3]) {
      session.select(id, {activeCell: {row: 8, col}, ranges: [{start: {row: 8, col}, end: {row: 10, col}}]});
      const before = session.snapshot();
      expect((await session.fillSelection({kind: "copy", direction: "down"})).status).toBe("committed");
      const after = session.snapshot();
      expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
      await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    }
    const adapter = new RuntimeWorkbookXlsxAdapter({}), document = session.snapshot().workbook.document();
    const exported = await adapter.export(document), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([
      {severity: "warning", code: "unsupported-cell-style", message: "Inherited workbook text colors on separate ordinary fonts were exported as explicit copies of the same raw color specification; later default-spec changes will not reach them."},
      {severity: "warning", code: "data-validation", message: "Checkbox presentation is exported as TRUE/FALSE validation without an Excel cell control.", sheetName: "Sheet1"},
    ]);
    expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const snapshot = loaded.runtime.snapshot(), importedId = snapshot.sheets[0].id;
      for (let row = 8; row <= 10; row++) {
        expect(snapshot.cell(importedId, {row, col: 0})?.input).toBe(`=B${row + 1}*2`);
        expect(snapshot.cell(importedId, {row, col: 0})?.value).toEqual({kind: "number", value: (row - 5) * 2});
        expect(snapshot.formats(importedId, {start: {row, col: 0}, end: {row, col: 0}})[0]?.format).toMatchObject({bgColor: {hex: "#fef3c7"}, bold: true});
        expect(getCellBorderStyle(snapshot.sheet(importedId).borderEdges, row, 0, "top")).toMatchObject({color: "#dc2626", lineStyle: "solid", width: 3});
        expect(snapshot.cell(importedId, {row, col: 3})?.value).toBe(true);
        expect(snapshot.dataValidation(importedId, {row, col: 3})?.rule).toMatchObject({condition: {kind: "boolean"}, presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject"});
      }
    } finally {loaded.runtime.dispose();}
  } finally {session.dispose();}
});
