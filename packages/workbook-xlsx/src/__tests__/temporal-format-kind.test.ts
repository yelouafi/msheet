import {expect, it} from "vitest";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {readXlsx} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
it("exports typed date id 14 and cleared temporal/percent sources as General", async () => {
  const r = createWorkbookRuntime({}, error => {throw error;});
  try {
    const sheetId = "sheet-1";
    await r.execute({kind: "cells.write", sheetId, writes: ["2024-01-02", "2024-01-02", "50%", "1.5%"].map((input, row) => ({row, col: 0, input}))});
    await r.execute({kind: "cells.clearFormatting", sheetId, ranges: [{start: {row: 1, col: 0}, end: {row: 3, col: 0}}]});
    const cells = r.snapshot().cells(sheetId, {start: {row: 0, col: 0}, end: {row: 3, col: 0}});
    expect(cells).toHaveLength(4);
    expect(cells.map(c => c.cell.source)).toEqual([{kind: "temporal", temporalKind: "date"}, {kind: "temporal", temporalKind: "date"}, {kind: "number", fractionDigits: 0, isPercent: true}, {kind: "number", fractionDigits: 1, isPercent: true}]);
    const exported = await new RuntimeWorkbookXlsxAdapter({}).export(r.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets).toHaveLength(1);
    const sheet = decoded.workbook.sheets[0]; expect(sheet.cells).toHaveLength(4);
    expect(sheet.cells.map(c => c.value)).toEqual([{kind: "number", value: 45293}, {kind: "number", value: 45293}, {kind: "number", value: 0.5}, {kind: "number", value: 0.015}]);
    expect(sheet.cells.map(c => decoded.workbook.styles[c.styleIndex ?? 0])).toEqual([{numberFormat: "m/d/yy", numberFormatId: 14}, {}, {}, {}]);
  } finally {r.dispose();}
});
