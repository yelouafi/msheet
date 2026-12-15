import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {readOoxmlArchive} from "@msheet/ooxml";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

it("exports a blank reference formula with v zero and reimports without result disagreement", async () => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const runtime = createWorkbookRuntime(options, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 6, input: "=A1"}]})).status).toBe("committed");
    const exported = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document(), options);
    expect(exported.warnings).toEqual([]);
    const archive = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
    expect(xml).toContain('<c cm="1" r="G1"><f ref="G1" t="array">A1</f><v>0</v></c>');
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, options, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    expect(imported.warnings).toEqual([]);
    expect(imported.document.results.cells["sheet-1"]).toHaveLength(1);
    expect(imported.document.results.cells["sheet-1"][0]).toMatchObject({row: 0, col: 6, data: {value: {kind: "number", value: 0}}});
    const loaded = loadWorkbookRuntime(imported.document, {...options, resultAgreement: "strict"}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.report).toMatchObject({changedCells: 0, samples: []});
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 6})?.value).toEqual({kind: "number", value: 0});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
