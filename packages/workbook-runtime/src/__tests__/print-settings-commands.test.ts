import { expect, it } from "vitest";
import type { WorksheetPrintSettings } from "@msheet/core/types";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import { createWorkbookRuntime, loadWorkbookRuntime } from "../index";
const sheetId = "sheet-1";
const settings = (): WorksheetPrintSettings => ({orientation: "landscape", paperSize: {kind: "preset", id: "a4"}, margins: {kind: "preset", id: "narrow"},
  scaling: {kind: "fit-width"}, printGridlines: true, printHeadings: false,
  printArea: [{start: {row: 0, col: 0}, end: {row: 5, col: 5}}], manualRowBreaks: [3], manualColumnBreaks: [2],
  repeatRows: {start: 0, end: 1}, repeatColumns: {start: 0, end: 0}, headerFooter: {header: {left: {kind: "sheet-name"}, center: {kind: "text", text: "Report"}}, footer: {right: {kind: "page-number"}}}});
const set = (settings: WorksheetPrintSettings | null) => ({kind: "sheet.setPrintSettings" as const, sheetId, settings});
const create = () => createWorkbookRuntime({rows: 10, cols: 10}, () => {});

it("owns full print settings, preserves formula results and supports exact history/reload", async () => {
  const runtime = create(); await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=2+3"}]});
  const before = runtime.snapshot(), input = settings(), expected = JSON.parse(JSON.stringify(input));
  const pending = runtime.execute(set(input)); input.printArea![0].end.row = 9;
  const outcome = await pending; expect(outcome.status).toBe("committed");
  const doc = runtime.snapshot().document(); expect(doc.sheets[sheetId].printSettings).toEqual(expected);
  expect(doc.results.cells).toEqual(before.document().results.cells);
  expect(doc.results.formulaEvaluations).toEqual(before.document().results.formulaEvaluations);
  const loaded = loadWorkbookRuntime(doc, {}, () => {}); if (loaded.status !== "loaded") throw new Error("Expected load");
  expect(loaded.runtime.snapshot().document()).toEqual(doc);
  if (outcome.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(doc);
});

it("replaces omitted optional settings and resets with null without producing no-op commits", async () => {
  const runtime = create(); expect((await runtime.execute(set(null))).status).toBe("unchanged");
  await runtime.execute(set(settings())); const before = runtime.snapshot();
  expect((await runtime.execute(set(settings()))).status).toBe("unchanged"); expect(runtime.snapshot()).toBe(before);
  const {printArea: _area, headerFooter: _header, ...replacement} = settings();
  await runtime.execute(set(replacement)); expect(runtime.snapshot().document().sheets[sheetId].printSettings).not.toHaveProperty("printArea");
  await runtime.execute(set(null)); expect(runtime.snapshot().document().sheets[sheetId]).not.toHaveProperty("printSettings");
});

it("rejects malformed geometry and later batch failure without changing the published version", async () => {
  const runtime = create(), before = runtime.snapshot();
  for (const patch of [{manualRowBreaks: [2, 2]}, {repeatRows: {start: 3, end: 1}}, {scaling: {kind: "percentage", percentage: 500}},
    {printArea: [{start: {row: 0, col: 0}, end: {row: 10, col: 0}}]}]) {
    expect(await runtime.execute(set({...settings(), ...patch} as WorksheetPrintSettings))).toMatchObject({status: "rejected", code: "invalidPrintSettings"});
    expect(runtime.snapshot()).toBe(before);
  }
  expect((await runtime.execute({kind: "workbook.batch", commands: [set(settings()), {kind: "sheet.rename", sheetId: "missing", name: "Bad"}]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
});

it("enforces protection and resource limits on print metadata changes", async () => {
  const runtime = create(); await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...defaults}}});
  expect((await runtime.execute(set(settings()))).status).toBe("rejected");
  const limited = createWorkbookRuntime({rows: 10, cols: 10, calculationLimits: {maxMaterializedCells: 1}}, () => {}), before = limited.snapshot();
  expect(await limited.execute(set(settings()))).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(limited.snapshot()).toBe(before);
});
