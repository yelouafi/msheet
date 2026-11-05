import {expect, it} from "vitest";
import {CALCULATION_SEMANTICS_VERSION, createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime-workbook-xlsx-adapter";

it("owns formula metadata at adapter construction rather than reading later caller mutations", async () => {
  const definition = {id: "custom", canonicalName: "CUSTOM", category: "test", impl: () => ({kind: "number" as const, value: 7})};
  const options = {formulaFunctionPacks: [{functions: [definition]}]};
  const runtime = createWorkbookRuntime(options, () => {}), adapter = new RuntimeWorkbookXlsxAdapter(options);
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=CUSTOM()"}]})).toMatchObject({status: "committed"});
    definition.impl = () => ({kind: "number", value: 99});
    definition.canonicalName = "CHANGED";
    options.formulaFunctionPacks[0].functions.length = 0;
    const exported = await adapter.export(runtime.snapshot().document());
    const imported = await adapter.import(exported.bytes), id = imported.document.sheetOrder[0];
    expect(imported.document.results.cells[id].find(cell => cell.row === 0 && cell.col === 0)?.data.value).toEqual({kind: "number", value: 7});
  } finally {runtime.dispose();}
});

it("owns direct parser options and evaluation before asynchronous archive decoding", async () => {
  const {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} = await import("../runtime");
  const definition = {id: "custom", canonicalName: "CUSTOM", category: "test", impl: () => ({kind: "number" as const, value: 7})};
  const options = {formulaFunctionPacks: [{functions: [definition]}]};
  const evaluation = {timeZoneOffsetMinutes: 0, time: 123456789, randomSeed: 42};
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=CUSTOM()"}]})).toMatchObject({status: "committed"});
    const exported = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document(), options);
    const pending = parseRuntimeXlsxWorkbook(exported.bytes, options, evaluation);
    definition.impl = () => ({kind: "number", value: 99});
    evaluation.time = 999999999; evaluation.randomSeed = 100;
    const imported = await pending, id = imported.document.sheetOrder[0];
    expect(imported.document.results.cells[id].find(cell => cell.row === 0 && cell.col === 0)?.data.value).toEqual({kind: "number", value: 7});
    expect(imported.document.results.evaluation).toEqual({timeZoneOffsetMinutes: 0, time: 123456789, randomSeed: 42, calculationSemantics: CALCULATION_SEMANTICS_VERSION});
  } finally {runtime.dispose();}
});
