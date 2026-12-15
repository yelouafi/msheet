import {expect, it} from "vitest";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

it.each(['=[@Amount]', '=Sales[Amount]', '="[1]Data!A1"'])("does not report local defined-name formula %s as an external workbook link", async refersTo => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  try {
    expect(await runtime.execute({kind: "name.setFormula", sheetId: "sheet-1", name: "CurrentAmount", baseCell: {row: 0, col: 0}, refersTo})).toMatchObject({status: "committed"});
    const exported = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    expect(exported.warnings.filter(warning => warning.code === "external-links")).toEqual([]);
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    expect(imported.warnings.filter(warning => warning.code === "external-links")).toEqual([]);
    expect(Object.values(imported.document.namedRanges).find(name => name.name === "CurrentAmount")?.refersTo).toBe(refersTo);
  } finally {runtime.dispose();}
});
