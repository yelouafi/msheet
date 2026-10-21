import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {OFFICE_COLOR_THEME, type ColorTheme} from "@msheet/core/colors";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
const id = "sheet-1", at = {row: 0, col: 0};
const range = {start: at, end: {row: 2, col: 0}};
const first = {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#404040", lt2: "#c0c0c0"}};
const second = {colors: {...first.colors, dk1: "#808080", lt2: "#808080"}};
const command = (colorTheme: ColorTheme, expectedColorTheme: ColorTheme = first) => ({kind: "workbook.setColorTheme" as const, colorTheme, expectedColorTheme});
async function commit(runtime: WorkbookRuntime, cmd: WorkbookCommand) {
  const result = await runtime.execute(cmd); expect(result.status).toBe("committed");
  if (result.status !== "committed") throw Error("Expected commit"); return result.commit;
}
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await commit(runtime, command(first, OFFICE_COLOR_THEME)); return runtime;
}
it("palette Apply changes linked font fill and both tinted border owners on two sheets with one exact undo and redo", async () => {
  const runtime = await fixture();
  await commit(runtime, {kind: "sheet.create", name: "Other"});
  for (const sheetId of [id, "sheet-2"]) {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{...at, input: "10"}, {row: 1, col: 0, input: "=A1*2"}]});
    await commit(runtime, {kind: "cells.format", sheetId, writes: [
      {...at, format: {textColor: {kind: "theme", slot: "dk1", tint: 0.5}, bgColor: {kind: "theme", slot: "lt2", tint: -0.5}}},
      {row: 1, col: 0, format: {textColor: "#9f9f9f", bgColor: "#606060"}}]});
    await commit(runtime, {kind: "cells.borders", sheetId, writes: [
      {...at, side: "right", style: {color: {kind: "theme", slot: "dk1", tint: 0.5}, width: 3, lineStyle: "double"}},
      {row: 0, col: 1, side: "left", style: {color: {kind: "theme", slot: "dk1", tint: -0.5}, width: 2, lineStyle: "dashed"}},
      {row: 1, col: 0, side: "right", style: {color: "#9f9f9f", width: 3, lineStyle: "double"}}]});
  }
  const old = runtime.snapshot(), oldDoc = old.document();
  const change = await commit(runtime, command(second)), next = runtime.snapshot();
  expect(next.document().sheets).toEqual(oldDoc.sheets);
  expect(next.document().defaultTextColor).toEqual({kind: "theme", slot: "dk1"});
  expect(next.sheets).toHaveLength(2);
  for (const sheetId of [id, "sheet-2"]) {
    expect(next.document().sheets[sheetId].cells).toHaveLength(2);
    expect(next.format(sheetId, at).format).toMatchObject({textColor: {hex: "#bfbfbf"}, bgColor: {hex: "#404040"}});
    expect(next.format(sheetId, {row: 1, col: 0}).format).toMatchObject({textColor: {hex: "#9f9f9f"}, bgColor: {hex: "#606060"}});
    expect(next.cell(sheetId, at)?.format).toEqual({textColor: {kind: "theme", slot: "dk1", tint: 0.5}, bgColor: {kind: "theme", slot: "lt2", tint: -0.5}});
    expect(next.cell(sheetId, {row: 1, col: 0})).toMatchObject({input: "=A1*2", value: {kind: "number", value: 20}});
    expect(next.resolvedBorders(sheetId)).toEqual({
      "v:1:0": {start: {style: {color: {hex: "#bfbfbf"}, width: 3, lineStyle: "double"}, order: sheetId === id ? 1 : 4}, end: {style: {color: {hex: "#404040"}, width: 2, lineStyle: "dashed"}, order: sheetId === id ? 2 : 5}},
      "v:1:1": {start: {style: {color: {hex: "#9f9f9f"}, width: 3, lineStyle: "double"}, order: sheetId === id ? 3 : 6}}});
    expect(old.format(sheetId, at).format).toMatchObject({textColor: {hex: "#9f9f9f"}, bgColor: {hex: "#606060"}});
    expect(old.resolvedBorders(sheetId)["v:1:0"]).toMatchObject({start: {style: {color: {hex: "#9f9f9f"}}}, end: {style: {color: {hex: "#202020"}}}});
  }
  await runtime.restore(change.history, "undo"); expect(runtime.snapshot().document()).toEqual(oldDoc);
  await runtime.restore(change.history, "redo"); expect(runtime.snapshot().document()).toEqual(next.document());
  runtime.dispose();
});
it("CAS compares normalized palette values after unrelated edits, queued dispatch, and a palette round trip", async () => {
  const runtime = await fixture();
  await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...at, input: "15"}]});
  const [changed, stale] = await Promise.all([runtime.execute(command(second)), runtime.execute(command(OFFICE_COLOR_THEME))]);
  expect(changed.status).toBe("committed"); expect(stale).toMatchObject({status: "rejected", code: "staleColorTheme"});
  expect(runtime.snapshot().colorTheme).toEqual(second);
  await commit(runtime, command(first, second));
  await commit(runtime, command(second, {colors: {...first.colors, dk1: "#404040".toUpperCase()}}));
  expect(runtime.snapshot().cell(id, at)?.input).toBe("15");
  expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(1);
  runtime.dispose();
});
it("invalid, stale and no-op palettes preserve snapshot identity and batch rejection is atomic", async () => {
  const runtime = await fixture(), before = runtime.snapshot();
  for (const invalid of [{colors: {...first.colors, dk1: "red"}}, {colors: {dk1: "#000000"}}, {colors: {...first.colors, extra: "#000000"}}]) {
    expect(await runtime.execute(command(invalid as ColorTheme))).toMatchObject({status: "rejected", code: "invalidColorTheme"});
    expect(runtime.snapshot()).toBe(before);
  }
  expect(await runtime.execute(command(second, OFFICE_COLOR_THEME))).toMatchObject({status: "rejected", code: "staleColorTheme"});
  expect(await runtime.execute(command({colors: {...first.colors, dk1: "#404040".toUpperCase()}}))).toMatchObject({status: "unchanged"});
  expect(runtime.snapshot()).toBe(before);
  expect(await runtime.execute({kind: "workbook.batch", commands: [command(second), command(OFFICE_COLOR_THEME)]})).toMatchObject({status: "rejected", code: "staleColorTheme"});
  expect(runtime.snapshot()).toBe(before);
  const change = await commit(runtime, {kind: "workbook.batch", commands: [command(second), {kind: "cells.write", sheetId: id, writes: [{...at, input: "42"}]}]});
  expect(runtime.snapshot().colorTheme).toEqual(second); expect(runtime.snapshot().cell(id, at)?.value).toEqual({kind: "number", value: 42});
  await runtime.restore(change.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  runtime.dispose();
});
it("hidden sheet protection blocks palette Apply and formatCells permission permits it", async () => {
  const runtime = await fixture();
  await commit(runtime, {kind: "sheet.create", name: "Hidden"});
  await commit(runtime, {kind: "sheet.setVisibility", sheetId: "sheet-2", visibility: "hidden"});
  await commit(runtime, {kind: "sheet.protect", sheetId: "sheet-2", definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  const before = runtime.snapshot();
  expect(await runtime.execute(command(second))).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(before);
  await commit(runtime, {kind: "sheet.unprotect", sheetId: "sheet-2"});
  await commit(runtime, {kind: "sheet.protect", sheetId: "sheet-2", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}}});
  await commit(runtime, command(second)); expect(runtime.snapshot().colorTheme).toEqual(second);
  runtime.dispose();
});
it("palette settlement updates concrete filters and SUBTOTAL without re-sorting or recalculating RAND", async () => {
  const runtime = await fixture();
  await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...at, input: "10"}, {row: 1, col: 0, input: "20"}, {row: 2, col: 0, input: "30"},
    {row: 0, col: 2, input: "=SUBTOTAL(109,A1:A3)"}, {row: 0, col: 3, input: "=RAND()"}]});
  await commit(runtime, {kind: "cells.format", sheetId: id, writes: [{...at, format: {bgColor: {kind: "theme", slot: "dk1"}}}, {row: 1, col: 0, format: {bgColor: "#404040"}}]});
  expect((await runtime.execute({kind: "range.sort", sheetId: id, range, hasHeaders: false, keys: [{kind: "color", col: 0, target: "bgColor", color: "#404040"}]})).status).toBe("unchanged");
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId: id}, range, hasHeaders: false, criteria: {0: {type: "color", target: "bgColor", color: "#404040"}}});
  const before = runtime.snapshot(), doc = before.document();
  expect(before.cell(id, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 30});
  expect(doc.results.formulaEvaluations[id]).toHaveLength(2);
  expect(doc.results.formulaEvaluations[id].find(entry => entry.col === 3)?.data).toBeDefined();
  const change = await commit(runtime, command(second)), after = runtime.snapshot();
  expect(after.sheet(id).filteredRows).toEqual({0: true, 2: true});
  expect(after.cell(id, {row: 0, col: 2})).toMatchObject({input: "=SUBTOTAL(109,A1:A3)", value: {kind: "number", value: 20}});
  expect(after.cell(id, {row: 0, col: 3})).toEqual(before.cell(id, {row: 0, col: 3}));
  expect(after.document().results.formulaEvaluations[id].find(entry => entry.col === 3)).toEqual(doc.results.formulaEvaluations[id].find(entry => entry.col === 3));
  expect(after.document().sheets[id]).toEqual(doc.sheets[id]);
  expect(after.cells(id, range).map(entry => entry.cell.input)).toEqual(["10", "20", "30"]);
  expect(after.document().sheets[id].cells).toHaveLength(5);
  await runtime.restore(change.history, "undo"); expect(runtime.snapshot().sheet(id).filteredRows).toEqual({2: true});
  await runtime.restore(change.history, "redo"); expect(runtime.snapshot().sheet(id).filteredRows).toEqual({0: true, 2: true});
  runtime.dispose();
});
it("absent native default and palette keep their authored absence on an equivalent Office no-op", async () => {
  const seed = createWorkbookRuntime({}, () => {}), {colorTheme: _theme, defaultTextColor: _default, ...doc} = seed.snapshot().document();
  const loaded = loadWorkbookRuntime(doc, {}, () => {}); expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime, before = runtime.snapshot();
  expect((await runtime.execute(command(OFFICE_COLOR_THEME, OFFICE_COLOR_THEME))).status).toBe("unchanged");
  expect(runtime.snapshot()).toBe(before);
  await commit(runtime, command(first, OFFICE_COLOR_THEME));
  expect(runtime.snapshot().document().defaultTextColor).toBeUndefined();
  expect(runtime.snapshot().format(id, at).format?.textColor).toBeUndefined();
  runtime.dispose(); seed.dispose();
});
it("table color filters settle immediately while a previously applied color sort retains its concrete key and row order", async () => {
  const runtime = await fixture();
  await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...at, input: "Amount"}, {row: 1, col: 0, input: "30"}, {row: 2, col: 0, input: "10"}, {row: 3, col: 0, input: "20"}]});
  await commit(runtime, {kind: "table.create", sheetId: id, start: at, end: {row: 3, col: 0}});
  await commit(runtime, {kind: "cells.format", sheetId: id, writes: [{row: 1, col: 0, format: {bgColor: "#ff0000"}}, {row: 2, col: 0, format: {bgColor: {kind: "theme", slot: "dk1"}}}, {row: 3, col: 0, format: {bgColor: "#404040"}}]});
  await commit(runtime, {kind: "table.sort", tableId: "table-1", keys: [{kind: "color", col: 0, target: "bgColor", color: "#404040"}]});
  await commit(runtime, {kind: "filter.set", target: {kind: "table", sheetId: id, tableId: "table-1"}, criteria: {0: {type: "color", target: "bgColor", color: "#404040"}}});
  const before = runtime.snapshot();
  expect(before.cells(id, {start: {row: 1, col: 0}, end: {row: 3, col: 0}}).map(entry => entry.cell.input)).toEqual(["10", "20", "30"]);
  await commit(runtime, command(second));
  const next = runtime.snapshot();
  expect(next.sheet(id).filteredRows).toEqual({1: true, 3: true});
  expect(next.tables).toEqual(before.tables); expect(Object.values(next.tables)).toHaveLength(1);
  expect(next.tables["table-1"].filter?.criteria).toEqual({0: {type: "color", target: "bgColor", color: "#404040"}});
  expect(next.tables["table-1"].filter?.sort).toEqual({kind: "color", col: 0, target: "bgColor", color: "#404040"});
  expect(next.document().sheets).toEqual(before.document().sheets);
  expect(next.document().sheets[id].cells).toHaveLength(4); runtime.dispose();
});
it("normalizes all palette slots and expected CAS values before publication or equivalent no-op", async () => {
  const runtime = await fixture();
  const expected = {colors: {...first.colors, accent1: "#4472C4"}};
  expect((await runtime.execute(command({colors: {...first.colors, accent1: "#ABC"}}, expected))).status).toBe("committed");
  const before = runtime.snapshot();
  expect(before.colorTheme.colors.accent1).toBe("#aabbcc");
  expect(Object.keys(before.colorTheme.colors)).toHaveLength(12);
  expect((await runtime.execute(command({colors: {...first.colors, accent1: "#AABBCC"}}, {colors: {...first.colors, accent1: "#abc"}}))).status).toBe("unchanged");
  expect(runtime.snapshot()).toBe(before); runtime.dispose();
});
