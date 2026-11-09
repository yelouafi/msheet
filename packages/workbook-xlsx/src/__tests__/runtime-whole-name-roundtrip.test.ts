import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {readXlsx} from "@msheet/xlsx";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

it("exports and reimports the whole-column name formula without finite endpoints", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 30}, error => {throw error;});
  try {
    expect(await runtime.execute({kind: "name.setFormula", sheetId: "sheet-1", name: "Data", baseCell: {row: 0, col: 0},
      refersTo: "='Sheet1'!$C:$C"})).toMatchObject({status: "committed"});
    const exported = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.definedNames).toEqual([{name: "Data", expression: "'Sheet1'!$C:$C"}]);
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    expect(Object.keys(imported.document.namedRanges)).toEqual(["DATA"]);
    expect(imported.document.namedRanges.DATA.refersTo).toBe("='Sheet1'!$C:$C");
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error("Expected loaded workbook");
    try {
      expect(loaded.runtime.snapshot().staticNamedReference("sheet-1", "Data")).toEqual({status: "resolved", areas: [
        {sheetId: "sheet-1", range: {start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}},
      ]});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
