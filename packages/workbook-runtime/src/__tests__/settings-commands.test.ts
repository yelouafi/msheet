import { expect, it, vi } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { inaccessibleFormulaResult } from "./helpers/inaccessible-formula-result";
import type { WorkbookCommand } from "../commands";
import type { CalculatedCell } from "../model/workbook";
import { readStoredCell } from "../internal/cell-store";
const origin = {row: 0, col: 0};
function value(runtime: WorkbookRuntime, col = 0) {
  const cell = readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], 0, col);
  return cell.present ? cell.value.value : null;
}

it("publishes new settings and dependent calculations together without reinterpreting literals", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [{functions: [{id: "setting", canonicalName: "SETTING", category: "test", impl: (_args, ctx) => ctx.conversion.locale!}]}]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...origin, input: "=SETTING()"}, {row: 0, col: 1, input: "1.5"}]});
  const before = runtime.read();
  const listener = vi.fn(() => {
    expect(runtime.read().state.document.settings.locale).toBe("fr-FR");
    expect(value(runtime)).toBe("fr-FR");
  });
  const unsubscribe = runtime.subscribe(listener);
  const result = await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: " "}});
  unsubscribe();
  expect(listener).toHaveBeenCalledTimes(1);
  expect(value(runtime, 1)).toEqual({kind: "number", value: 1.5});
  const after = runtime.read();
  expect((await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR"}})).status).toBe("unchanged");
  if (result.status !== "committed") throw Error("Expected commit");
  await runtime.restore(result.commit.history, "undo");
  expect(runtime.read().state).toBe(before.state);
  await runtime.restore(result.commit.history, "redo");
  expect(runtime.read().state).toBe(after.state);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 2, input: "1,5"}]});
  expect(value(runtime, 2)).toEqual({kind: "number", value: 1.5});
});

it("renames workbook-qualified name references and rejects ambiguous worksheet qualifiers", async () => {
  const runtime = new WorkbookRuntime({settings: {workbookName: "Book"}}, () => {});
  await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "name.setFormula", name: "Rate", sheetId: "sheet-1", baseCell: origin, refersTo: "=7"},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{...origin, input: "=book!Rate"}, {row: 0, col: 1, input: '="Book!Rate"'}]},
  ]});
  await runtime.execute({kind: "workbook.setSettings", settings: {workbookName: "New Book"}});
  expect(value(runtime)).toEqual({kind: "number", value: 7});
  expect(value(runtime, 1)).toBe("Book!Rate");
  const before = runtime.read();
  expect((await runtime.execute({kind: "workbook.setSettings", settings: {workbookName: "Sheet1"}})).status).toBe("rejected");
  expect((await runtime.execute({kind: "sheet.create", name: "New Book"})).status).toBe("rejected");
  expect((await runtime.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "New Book"})).status).toBe("rejected");
  expect(runtime.read()).toBe(before);
});

it("rejects unknown and invalid settings without partial changes", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  const before = runtime.read();
  for (const settings of [{locale: "not_a_locale"}, {displayLanguage: "fr"}, {locale: "fr-FR", functionLanguage: "invalid"}]) {
    expect((await runtime.execute({kind: "workbook.setSettings", settings} as unknown as WorkbookCommand)).status).toBe("rejected");
    expect(runtime.read()).toBe(before);
  }
});

it("explicitly recalculates volatile formulas or all formulas through normal history", async () => {
  let steady = 0, ticking = 0;
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [{functions: [
    {id: "steady", canonicalName: "STEADY", category: "test", impl: () => { steady++; return {kind: "number", value: 1}; }},
    {id: "ticking", canonicalName: "TICKING", category: "test", volatile: true, impl: () => ({kind: "number", value: ++ticking})},
  ]}]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...origin, input: "=STEADY()"}, {row: 0, col: 1, input: "=TICKING()"}]});
  const before = runtime.read();
  const result = await runtime.execute({kind: "workbook.recalculate", mode: "volatile"});
  expect([steady, ticking]).toEqual([1, 2]);
  if (result.status !== "committed") throw Error("Expected commit");
  await runtime.restore(result.commit.history, "undo");
  expect(runtime.read().state).toBe(before.state);
  expect([steady, ticking]).toEqual([1, 2]);
  await runtime.execute({kind: "workbook.recalculate", mode: "all"});
  expect([steady, ticking]).toEqual([2, 3]);
});

it("discards settings if dependent calculation throws", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [{functions: [{
    id: "guard", canonicalName: "GUARD", category: "test",
    impl: (_args, ctx) => ctx.conversion.locale === "fr-FR" ? inaccessibleFormulaResult() : {kind: "number", value: 1},
  }]}]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...origin, input: "=GUARD()"}]});
  const before = runtime.read();
  const listener = vi.fn();
  runtime.subscribe(listener);
  await expect(runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR"}})).rejects.toThrow("Host result unavailable");
  expect(runtime.read()).toBe(before);
  expect(listener).not.toHaveBeenCalled();
  expect((await runtime.execute({kind: "workbook.setSettings", settings: {locale: "en-GB"}})).status).toBe("committed");
});
