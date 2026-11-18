import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import type {CellFormat, ResolvedCellFormat, BorderEdge, ResolvedBorder} from "@msheet/core/types";
import {expect, expectTypeOf, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument, type WorkbookRuntime, type WorkbookCommand} from "../index";
import {resolvedColorHex, OFFICE_COLOR_THEME, type ColorSpec} from "@msheet/core/colors";
const id = "sheet-1", at = {row: 0, col: 0};
const range = (row = 0, col = 0, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const theme = {colors: {...OFFICE_COLOR_THEME.colors, lt1: "#112233", dk1: "#404040", lt2: "#c0c0c0", dk2: "#334455", accent1: "#2468ac"}};
function fixture(defaultTextColor: ColorSpec | null = {kind: "theme", slot: "dk1"}, palette = theme) {
  const initial = createWorkbookRuntime({rows: 12, cols: 8}, () => {}), document = {...initial.snapshot().document(), colorTheme: palette, defaultTextColor: defaultTextColor ?? undefined};
  const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  initial.dispose(); return loaded.runtime;
}
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw Error("Expected commit");
  return result.commit;
}
it("retains authored font fill and border references, RGB twins, zero noops and exact snapshot history", async () => {
  expectTypeOf<ResolvedCellFormat>().not.toExtend<CellFormat>();
  expectTypeOf<ResolvedBorder>().not.toExtend<BorderEdge>();
  const runtime = fixture();
  const format = {textColor: {kind: "theme", slot: "dk1", tint: 0.5}, bgColor: {kind: "theme", slot: "lt2", tint: -0.5}} as const;
  await commit(runtime, {kind: "cells.formatRanges", sheetId: id, ranges: [range()], format});
  await commit(runtime, {kind: "cells.borders", sheetId: id, writes: [{...at, side: "right", style: {color: {kind: "theme", slot: "accent1"}, width: 3, lineStyle: "double"}}]});
  await commit(runtime, {kind: "cells.format", sheetId: id, writes: [{row: 1, col: 0, format: {textColor: "#9f9f9f", bgColor: "#606060"}}]});
  const old = runtime.snapshot();
  expect(old.cell(id, at)?.format).toEqual(format);
  expect(resolvedColorHex(old.format(id, at).format!.textColor!)).toBe("#9f9f9f");
  expect(resolvedColorHex(old.format(id, at).format!.bgColor!)).toBe("#606060");
  expect(old.format(id, at)).toEqual(old.format(id, {row: 1, col: 0}));
  expect(old.cell(id, {row: 1, col: 0})?.format).toEqual({textColor: "#9f9f9f", bgColor: "#606060"});
  expect(old.resolvedBorders(id)).toEqual({"v:1:0": {start: {style: {color: {hex: "#2468ac"}, width: 3, lineStyle: "double"}, order: 1}}});
  const edit = await commit(runtime, {kind: "cells.format", sheetId: id, writes: [{...at, format: {textColor: {kind: "theme", slot: "lt1", tint: -0}}}]});
  expect(runtime.snapshot().cell(id, at)?.format?.textColor).toEqual({kind: "theme", slot: "lt1"});
  expect((await runtime.execute({kind: "cells.format", sheetId: id, writes: [{...at, format: {textColor: {kind: "theme", slot: "lt1", tint: 0}}}]})).status).toBe("unchanged");
  expect(resolvedColorHex(old.format(id, at).format!.textColor!)).toBe("#9f9f9f");
  await runtime.restore(edit.history, "undo"); expect(runtime.snapshot().document()).toEqual(old.document());
  await runtime.restore(edit.history, "redo"); expect(resolvedColorHex(runtime.snapshot().format(id, at).format!.textColor!)).toBe("#112233");
  await commit(runtime, {kind: "sheet.create", name: "Other"});
  await commit(runtime, {kind: "cells.format", sheetId: "sheet-2", writes: [{...at, format}]});
  expect(resolvedColorHex(runtime.snapshot().format("sheet-2", at).format!.textColor!)).toBe("#9f9f9f");
  expect(runtime.snapshot().document().colorTheme).toEqual(theme);
});
it("uses destination palette while retaining source default specs, including blank formatted copies", async () => {
  const source = fixture({kind: "theme", slot: "lt2", tint: -0.5});
  const target = fixture({kind: "theme", slot: "dk1"}, {colors: {...theme.colors, lt2: "#404040", accent1: "#ff0000"}});
  await commit(source, {kind: "cells.format", sheetId: id, writes: [{...at, format: {bgColor: {kind: "theme", slot: "accent1", tint: 0.5}}}]});
  const capture = source.snapshot().captureRange(id, range(0, 0, 1, 0)), wire = exportWorkbookRangeDocument(capture);
  expect(wire.colorContext).toEqual({defaultTextColor: {kind: "theme", slot: "lt2", tint: -0.5}, colorTheme: theme});
  expect(wire.sheet.cells).toHaveLength(1);
  await commit(target, {kind: "range.paste", source: importWorkbookRangeDocument(wire), targetSheetId: id, targetStart: at});
  expect(target.snapshot().cells(id, range(0, 0, 1, 0))).toHaveLength(2);
  expect(target.snapshot().cell(id, {row: 1, col: 0})?.format?.textColor).toEqual({kind: "theme", slot: "lt2", tint: -0.5});
  expect(resolvedColorHex(target.snapshot().format(id, at).format!.textColor!)).toBe("#202020");
  expect(resolvedColorHex(target.snapshot().format(id, at).format!.bgColor!)).toBe("#ff7f7f");
  await commit(target, {kind: "range.pasteSpecial", sources: [capture], targetSheetId: id, targetRange: range(3, 1, 4, 1), options: {mode: "formats", operation: "none", transpose: false, skipBlanks: false}});
  expect(target.snapshot().cell(id, {row: 4, col: 1})?.format?.textColor).toEqual({kind: "theme", slot: "lt2", tint: -0.5});
  expect(target.snapshot().document().colorTheme?.colors.lt2).toBe("#404040");
  const rgb = fixture("#abcdef");
  await commit(target, {kind: "range.paste", source: rgb.snapshot().captureRange(id, range()), targetSheetId: id, targetStart: {row: 7, col: 0}});
  expect(target.snapshot().cell(id, {row: 7, col: 0})?.format?.textColor).toBe("#abcdef");
  await commit(source, {kind: "range.copy", sourceSheetId: id, sourceRange: range(), targetSheetId: id, targetStart: {row: 5, col: 0}});
  expect(source.snapshot().cell(id, {row: 5, col: 0})?.format?.textColor).toBeUndefined();
});
it("rejects invalid theme fields atomically and rejects linked CF at command document and clipboard boundaries", async () => {
  const runtime = fixture(), before = runtime.snapshot().document();
  const invalid = {kind: "theme", slot: "bad"};
  expect((await runtime.execute({kind: "cells.format", sheetId: id, writes: [{...at, format: {bold: true}}, {row: 1, col: 0, format: {textColor: invalid}}]} as unknown as WorkbookCommand)).status).toBe("rejected");
  expect(runtime.snapshot().document()).toEqual(before);
  expect((await runtime.execute({kind: "cells.borders", sheetId: id, writes: [{...at, side: "right", style: {width: 3}}, {row: 1, col: 0, side: "right", style: {color: invalid}}]} as unknown as WorkbookCommand)).status).toBe("rejected");
  expect(runtime.snapshot().document()).toEqual(before);
  const definition = {ranges: [range()], condition: {type: "formula", formula: "=TRUE"}, format: {bgColor: {kind: "theme", slot: "dk1"}}};
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: id, definition} as unknown as WorkbookCommand)).status).toBe("rejected");
  expect(runtime.snapshot().document()).toEqual(before);
  const document = {...before, sheets: {...before.sheets, [id]: {...before.sheets[id], conditionalFormats: [{...definition, id: "r", priority: 0}]}}};
  expect(loadWorkbookRuntime(document, {}, () => {}).status).toBe("rejected");
  const wire = exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, range()));
  expect(() => importWorkbookRangeDocument({...wire, sheet: {...wire.sheet, conditionalFormats: [{...definition, id: "r", priority: 0}]}})).toThrow("concrete RGB");
  expect(loadWorkbookRuntime({...before, defaultTextColor: invalid}, {}, () => {}).status).toBe("rejected");
  expect(loadWorkbookRuntime({...before, colorTheme: {colors: {dk1: "#000000"}}}, {}, () => {}).status).toBe("rejected");
});
it("new workbooks explicitly link dk1 and RGB-only same-version documents keep concrete authorship", () => {
  const fresh = createWorkbookRuntime({}, () => {});
  expect(fresh.snapshot().document().defaultTextColor).toEqual({kind: "theme", slot: "dk1"});
  expect(resolvedColorHex(fresh.snapshot().format(id, at).format!.textColor!)).toBe("#000000");
  const old = fixture(null);
  expect(old.snapshot().document().defaultTextColor).toBeUndefined();
  expect(old.snapshot().cell(id, at)).toBeUndefined();
});
it("raw links and border ownership survive copy fill move sort structure and sheet duplication", async () => {
  const runtime = fixture(), format = {textColor: {kind: "theme", slot: "dk2", tint: -0.25}, bgColor: {kind: "theme", slot: "accent1", tint: 0.5}} as const;
  await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...at, input: "2"}]});
  await commit(runtime, {kind: "cells.format", sheetId: id, writes: [{...at, format}]});
  await commit(runtime, {kind: "cells.borders", sheetId: id, writes: [{...at, side: "right", style: {color: {kind: "theme", slot: "hlink", tint: 0.5}, width: 2, lineStyle: "dashed"}}]});
  await commit(runtime, {kind: "sheet.create", name: "Other"});
  await commit(runtime, {kind: "range.copy", sourceSheetId: id, sourceRange: range(), targetSheetId: "sheet-2", targetStart: at});
  expect(runtime.snapshot().cell("sheet-2", at)?.format).toEqual(format);
  await commit(runtime, {kind: "range.fill", sheetId: id, range: range(0, 0, 1, 0), options: {kind: "copy", direction: "down"}});
  expect(runtime.snapshot().cell(id, {row: 1, col: 0})?.format).toEqual(format);
  await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 1, col: 0, input: "1"}]});
  await commit(runtime, {kind: "range.sort", sheetId: id, range: range(0, 0, 1, 0), hasHeaders: false, keys: [{kind: "value", col: 0, order: "asc"}]});
  expect(runtime.snapshot().cell(id, at)).toMatchObject({value: {kind: "number", value: 1}, format});
  await commit(runtime, {kind: "range.move", sourceSheetId: id, sourceRange: range(), targetSheetId: id, targetStart: {row: 3, col: 0}});
  expect(runtime.snapshot().cell(id, {row: 3, col: 0})?.format).toEqual(format);
  await commit(runtime, {kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 0, count: 1});
  expect(runtime.snapshot().cell(id, {row: 4, col: 0})?.format).toEqual(format);
  await commit(runtime, {kind: "sheet.duplicate", sheetId: id, beforeSheetId: null});
  const document = runtime.snapshot().document();
  expect(document.sheetOrder).toHaveLength(3);
  expect(document.sheets["sheet-3"].cells).toHaveLength(2);
  expect(document.sheets["sheet-3"].cells[1].data.format).toEqual(format);
  expect(Object.keys(document.sheets[id].borderEdges)).toHaveLength(2);
  expect(document.sheets[id].borderEdges["v:1:4"]?.start?.style).toEqual({color: {kind: "theme", slot: "hlink", tint: 0.5}, width: 2, lineStyle: "dashed"});
  expect(document.sheets["sheet-3"].borderEdges).toEqual(document.sheets[id].borderEdges);
  expect(document.colorTheme).toEqual(theme);
  expect(document.defaultTextColor).toEqual({kind: "theme", slot: "dk1"});
});
it("table conversion keeps explicit linked fills and materializes only concrete table defaults", async () => {
  const runtime = fixture();
  await commit(runtime, {kind: "table.create", sheetId: id, start: at, end: {row: 2, col: 0}});
  await commit(runtime, {kind: "cells.format", sheetId: id, writes: [{row: 1, col: 0, format: {bgColor: {kind: "theme", slot: "accent1", tint: 0.5}}}]});
  await commit(runtime, {kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
  expect(Object.keys(runtime.snapshot().tables)).toHaveLength(0);
  expect(runtime.snapshot().cell(id, {row: 1, col: 0})?.format?.bgColor).toEqual({kind: "theme", slot: "accent1", tint: 0.5});
  expect(runtime.snapshot().cell(id, at)?.format).toEqual({bgColor: "#1f5f7a", textColor: "#ffffff", bold: true});
});
it("color criteria observe the shared palette resolver while sorting keeps authored links", async () => {
  const runtime = fixture();
  await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...at, input: "Linked"}, {row: 1, col: 0, input: "RGB"}, {row: 2, col: 0, input: "Other"}]});
  await commit(runtime, {kind: "cells.format", sheetId: id, writes: [{...at, format: {bgColor: {kind: "theme", slot: "accent1"}}}, {row: 1, col: 0, format: {bgColor: "#2468ac"}}]});
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId: id}, range: range(0, 0, 2, 0), hasHeaders: false, criteria: {0: {type: "color", target: "bgColor", color: "#2468ac"}}});
  const old = runtime.snapshot();
  expect(old.sheet(id).filteredRows).toEqual({2: true});
  const changed = {...old.document(), colorTheme: {colors: {...theme.colors, accent1: "#ff0000"}}, results: {...old.document().results, filteredRows: {[id]: {0: true, 2: true}}}};
  const next = loadWorkbookRuntime(changed, {}, () => {});
  expect(next.status).toBe("loaded"); if (next.status !== "loaded") throw Error(next.message);
  expect(next.runtime.snapshot().sheet(id).filteredRows).toEqual({0: true, 2: true});
  expect(resolvedColorHex(old.format(id, at).format!.bgColor!)).toBe("#2468ac");
  expect(resolvedColorHex(next.runtime.snapshot().format(id, at).format!.bgColor!)).toBe("#ff0000");
  await commit(next.runtime, {kind: "filter.set", target: {kind: "range", sheetId: id}, range: range(0, 0, 2, 0), hasHeaders: false, criteria: {}});
  expect(next.runtime.snapshot().sheet(id).filteredRows).toEqual({});
  await commit(next.runtime, {kind: "range.sort", sheetId: id, range: range(0, 0, 2, 0), hasHeaders: false, keys: [{kind: "color", col: 0, target: "bgColor", color: "#2468ac"}]});
  expect(next.runtime.snapshot().cells(id, range(0, 0, 2, 0))).toHaveLength(3);
  expect(next.runtime.snapshot().cell(id, at)).toMatchObject({value: "RGB", format: {bgColor: "#2468ac"}});
  expect(next.runtime.snapshot().cell(id, {row: 1, col: 0})).toMatchObject({value: "Linked", format: {bgColor: {kind: "theme", slot: "accent1"}}});
});
it("keeps the concrete hyperlink default below authored and conditional font colors", async () => {
  const runtime = fixture();
  await commit(runtime, {kind: "cells.annotate", sheetId: id, writes: [{...at, hyperlink: {kind: "external", target: "https://example.com"}}]});
  expect(resolvedColorHex(runtime.snapshot().format(id, at).format!.textColor!)).toBe("#0563c1");
  await commit(runtime, {kind: "cells.format", sheetId: id, writes: [{...at, format: {textColor: {kind: "theme", slot: "dk1"}}}]});
  expect(resolvedColorHex(runtime.snapshot().format(id, at).format!.textColor!)).toBe("#404040");
  await commit(runtime, {kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [range()], condition: {type: "formula", formula: "=TRUE"}, format: {textColor: "#ff0000"}}});
  expect(resolvedColorHex(runtime.snapshot().format(id, at).format!.textColor!)).toBe("#ff0000");
});
it("preserves concrete absent-source defaults, values-only formats, and atomic cross-default preparation budgets", async () => {
  const old = fixture(null), target = fixture();
  await commit(target, {kind: "range.paste", source: old.snapshot().captureRange(id, range()), targetSheetId: id, targetStart: at});
  expect(target.snapshot().cell(id, at)?.format).toEqual({textColor: "#000000"});
  const source = fixture("#abcdef");
  await commit(target, {kind: "cells.write", sheetId: id, writes: [{row: 3, col: 0, input: "Keep"}]});
  await commit(target, {kind: "cells.format", sheetId: id, writes: [{row: 3, col: 0, format: {bgColor: "#123456"}}]});
  await commit(target, {kind: "range.pasteSpecial", sources: [source.snapshot().captureRange(id, range())], targetSheetId: id, targetRange: range(3, 0), options: {mode: "values", operation: "none", transpose: false, skipBlanks: false}});
  expect(target.snapshot().cell(id, {row: 3, col: 0})).toMatchObject({input: "", value: null, format: {bgColor: "#123456"}});
  expect(target.snapshot().cell(id, {row: 3, col: 0})?.format?.textColor).toBeUndefined();
  const bounded = createWorkbookRuntime({rows: 12, cols: 8, calculationLimits: {maxMaterializedCells: 50}}, () => {}), before = bounded.snapshot().document();
  expect(await bounded.execute({kind: "range.paste", source: source.snapshot().captureRange(id, range(0, 0, 11, 7)), targetSheetId: id, targetStart: at})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(bounded.snapshot().document()).toEqual(before);
  expect(bounded.snapshot().document().sheets[id].cells).toHaveLength(0);
});

it.each([false, true])("absent native text defaults keep default-color filters matching, hyperlink=%s", async hyperlink => {
  const seed = createWorkbookRuntime({}, () => {});
  const {defaultTextColor: _default, colorTheme: _theme, ...document} = seed.snapshot().document();
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...at, input: "Plain"}]});
  if (hyperlink) await commit(runtime, {kind: "cells.annotate", sheetId: id, writes: [{...at, hyperlink: {kind: "external", target: "https://example.com"}}]});
  expect(runtime.snapshot().document().defaultTextColor).toBeUndefined();
  expect(runtime.snapshot().cell(id, at)?.format?.textColor).toBeUndefined();
  expect(runtime.snapshot().format(id, at).format?.textColor).toBeUndefined();
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId: id}, range: range(), hasHeaders: false,
    criteria: {0: {type: "color", target: "textColor"}}});
  expect(runtime.snapshot().sheet(id).filteredRows).toEqual({});
  expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(1);
  runtime.dispose(); seed.dispose();
});

it("rejects invalid concrete CF create and update without publishing unreadable state, and canonicalizes RGB", async () => {
  const runtime = fixture();
  const definition = {ranges: [range()], condition: {type: "formula", formula: "=TRUE"} as const, format: {textColor: "red"}};
  const before = runtime.snapshot();
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: id, definition})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  await commit(runtime, {kind: "conditionalFormat.create", sheetId: id, definition: {...definition, format: {textColor: "#ABC", bgColor: "#AABBCC"}}});
  const good = runtime.snapshot();
  expect(good.document().sheets[id].conditionalFormats).toHaveLength(1);
  expect(good.document().sheets[id].conditionalFormats![0].format).toEqual({textColor: "#aabbcc", bgColor: "#aabbcc"});
  expect(good.format(id, at).format?.textColor).toEqual({hex: "#aabbcc"});
  expect((await runtime.execute({kind: "conditionalFormat.update", sheetId: id, ruleId: good.document().sheets[id].conditionalFormats![0].id,
    definition: {...definition, format: {bgColor: "red"}}})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(good);
  expect(loadWorkbookRuntime(good.document(), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {}).status).toBe("loaded");
});
it.each(["manual", "formula", "explicit", "explicitFormula"] as const)("cross-default rich and formats paste retain hyperlink presentation: %s", async kind => {
  const source = fixture("#404040"), target = fixture("#ff0000");
  await commit(source, {kind: "cells.write", sheetId: id, writes: [{...at, input: (kind === "formula" || kind === "explicitFormula") ? '=HYPERLINK("https://example.com","Link")' : "Link"}]});
  if (kind !== "formula" && kind !== "explicitFormula") await commit(source, {kind: "cells.annotate", sheetId: id, writes: [{...at, hyperlink: {kind: "external", target: "https://example.com"}}]});
  if ((kind === "explicit" || kind === "explicitFormula")) await commit(source, {kind: "cells.format", sheetId: id, writes: [{...at, format: {textColor: {kind: "theme", slot: "dk1", tint: 0.5}}}]});
  const wire = exportWorkbookRangeDocument(source.snapshot().captureRange(id, range()));
  expect(wire.sheet.cells).toHaveLength(1);
  expect(wire.sheet.cells[0].data.format?.textColor).toEqual((kind === "explicit" || kind === "explicitFormula") ? {kind: "theme", slot: "dk1", tint: 0.5} : undefined);
  const captured = importWorkbookRangeDocument(wire);
  await commit(target, {kind: "range.paste", source: captured, targetSheetId: id, targetStart: at});
  expect(target.snapshot().format(id, at).format?.textColor).toEqual({hex: (kind === "explicit" || kind === "explicitFormula") ? "#9f9f9f" : "#0563c1"});
  expect(target.snapshot().cell(id, at)?.format?.textColor).not.toBe("#404040");
  await commit(target, {kind: "cells.write", sheetId: id, writes: [{row: 2, col: 0, input: "Plain target"}]});
  expect((await target.execute({kind: "range.pasteSpecial", sources: [captured], targetSheetId: id, targetRange: range(2, 0), options: {mode: "formats", operation: "none", transpose: false, skipBlanks: false}})).status).toBe((kind === "explicit" || kind === "explicitFormula") ? "committed" : "unchanged");
  expect(target.snapshot().cell(id, {row: 2, col: 0})?.format?.textColor).toEqual((kind === "explicit" || kind === "explicitFormula") ? {kind: "theme", slot: "dk1", tint: 0.5} : undefined);
  expect(target.snapshot().format(id, {row: 2, col: 0}).format?.textColor).toEqual({hex: (kind === "explicit" || kind === "explicitFormula") ? "#9f9f9f" : "#ff0000"});
  expect(target.snapshot().document().defaultTextColor).toBe("#ff0000");
  expect(target.snapshot().document().sheets[id].cells).toHaveLength(2);
});
it.each(["#404040", "#202020"])("Automatic font filters and sort classify the source reference with dk1=%s", async dk1 => {
  const runtime = fixture({kind: "theme", slot: "dk1"}, {colors: {...theme.colors, dk1}});
  await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "RGB"}, {row: 1, col: 0, input: "Inherited"}, {row: 2, col: 0, input: "Reference"}]});
  await commit(runtime, {kind: "cells.format", sheetId: id, writes: [{...at, format: {textColor: "#404040"}}, {row: 2, col: 0, format: {textColor: {kind: "theme", slot: "dk1"}}}]});
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId: id}, range: range(0, 0, 2, 0), hasHeaders: false, criteria: {0: {type: "color", target: "textColor"}}});
  expect(runtime.snapshot().sheet(id).filteredRows).toEqual({0: true});
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId: id}, criteria: {0: {type: "color", target: "textColor", color: "#404040"}}});
  expect(runtime.snapshot().sheet(id).filteredRows).toEqual({1: true, 2: true});
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId: id}, criteria: {}});
  expect(runtime.snapshot().sheet(id).filteredRows).toEqual({});
  await commit(runtime, {kind: "range.sort", sheetId: id, range: range(0, 0, 2, 0), hasHeaders: false, keys: [{kind: "color", col: 0, target: "textColor"}]});
  expect(runtime.snapshot().cells(id, range(0, 0, 2, 0)).map(entry => entry.cell.value)).toEqual(["Inherited", "Reference", "RGB"]);
  expect(runtime.snapshot().cell(id, {row: 1, col: 0})?.format?.textColor).toEqual({kind: "theme", slot: "dk1"});
});

it.each([true, false])("Automatic classification keeps hyperlink presentation provenance separate, stored default=%s", async stored => {
  const runtime = fixture(stored ? {kind: "theme", slot: "dk1"} : null);
  await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...at, input: "Inherited"}, {row: 1, col: 0, input: "Link"},
    {row: 2, col: 0, input: '=HYPERLINK("https://example.com","Formula")'}, {row: 3, col: 0, input: "Explicit link"}, {row: 4, col: 0, input: "RGB"}, {row: 5, col: 0, input: "Tint"}]});
  await commit(runtime, {kind: "cells.annotate", sheetId: id, writes: [1, 3].map(row => ({row, col: 0, hyperlink: {kind: "external" as const, target: "https://example.com"}}))});
  await commit(runtime, {kind: "cells.format", sheetId: id, writes: [{row: 3, col: 0, format: {textColor: {kind: "theme", slot: "dk1"}}},
    {row: 4, col: 0, format: {textColor: "#000000"}}, {row: 5, col: 0, format: {textColor: {kind: "theme", slot: "dk1", tint: 0.5}}}]});
  const entries = runtime.snapshot().formats(id, range(0, 0, 5, 0));
  expect(entries).toHaveLength(6);
  expect(entries.map(entry => entry.textColorAutomatic)).toEqual(stored ? [true, false, false, true, false, false] : [true, true, true, false, false, false]);
  expect(entries[3].textColorSource).toBeUndefined();
  expect(entries[3].format?.textColor).toEqual({hex: "#404040"});
  expect(entries[5].format?.textColor).toEqual({hex: "#9f9f9f"});
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId: id}, range: range(0, 0, 5, 0), hasHeaders: false, criteria: {0: {type: "color", target: "textColor"}}});
  expect(runtime.snapshot().sheet(id).filteredRows).toEqual(stored ? {1: true, 2: true, 4: true, 5: true} : {3: true, 4: true, 5: true});
});
it("CF matching an RGB stored default is Automatic by the composed specification", async () => {
  const runtime = fixture("#404040");
  await commit(runtime, {kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [range()], condition: {type: "formula", formula: "=TRUE"}, format: {textColor: "#404040"}}});
  expect(runtime.snapshot().format(id, at).textColorAutomatic).toBe(true);
  expect(runtime.snapshot().format(id, at).textColorSource).toBeUndefined();
});
it("resolves positive and negative border tints for both owners across palette snapshots and history", async () => {
  const runtime = fixture();
  const edit = await commit(runtime, {kind: "cells.borders", sheetId: id, writes: [
    {...at, side: "right", style: {color: {kind: "theme", slot: "dk1", tint: 0.5}, width: 3, lineStyle: "double"}},
    {row: 0, col: 1, side: "left", style: {color: {kind: "theme", slot: "dk1", tint: -0.5}, width: 2, lineStyle: "dashed"}}]});
  const old = runtime.snapshot();
  expect(old.resolvedBorders(id)).toEqual({"v:1:0": {start: {style: {color: {hex: "#9f9f9f"}, width: 3, lineStyle: "double"}, order: 1}, end: {style: {color: {hex: "#202020"}, width: 2, lineStyle: "dashed"}, order: 2}}});
  const loaded = loadWorkbookRuntime({...old.document(), colorTheme: {colors: {...theme.colors, dk1: "#808080"}}}, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().resolvedBorders(id)["v:1:0"]).toMatchObject({start: {style: {color: {hex: "#bfbfbf"}}}, end: {style: {color: {hex: "#404040"}}}});
  expect(old.resolvedBorders(id)["v:1:0"]).toMatchObject({start: {style: {color: {hex: "#9f9f9f"}}}, end: {style: {color: {hex: "#202020"}}}});
  await runtime.restore(edit.history, "undo"); expect(runtime.snapshot().resolvedBorders(id)).toEqual({});
  await runtime.restore(edit.history, "redo"); expect(runtime.snapshot().resolvedBorders(id)).toEqual(old.resolvedBorders(id));
});

it("portable conditional formula hyperlinks retain raw absence through copy, dependency edits, undo and strict reload", async () => {
  const runtime = fixture();
  await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...at, input: '=IF(B1,HYPERLINK("https://example.com","Link"),"Plain")'}, {row: 0, col: 1, input: "TRUE"}]});
  const wire = exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, range(0, 0, 0, 1)));
  expect(wire.sheet.cells).toHaveLength(2);
  expect(wire.sheet.cells[0].data.format).toBeUndefined();
  const pasted = await commit(runtime, {kind: "range.paste", source: importWorkbookRangeDocument(wire), targetSheetId: id, targetStart: {row: 2, col: 0}});
  expect(runtime.snapshot().cell(id, {row: 2, col: 0})).toMatchObject({input: '=IF(B3,HYPERLINK("https://example.com","Link"),"Plain")', value: "Link", formulaHyperlinkTarget: "https://example.com"});
  expect(runtime.snapshot().cell(id, {row: 2, col: 0})?.format?.textColor).toBeUndefined();
  expect(runtime.snapshot().format(id, {row: 2, col: 0}).format?.textColor).toEqual({hex: "#0563c1"});
  await runtime.restore(pasted.history, "undo"); expect(runtime.snapshot().cell(id, {row: 2, col: 0})).toBeUndefined();
  await runtime.restore(pasted.history, "redo");
  const edit = await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{row: 2, col: 1, input: "FALSE"}]});
  const plain = runtime.snapshot();
  expect(plain.cell(id, {row: 2, col: 0})?.value).toBe("Plain");
  expect(plain.cell(id, {row: 2, col: 0})?.formulaHyperlinkTarget).toBeUndefined();
  expect(plain.cell(id, {row: 2, col: 0})?.format).toBeUndefined();
  expect(plain.format(id, {row: 2, col: 0}).format?.textColor).toEqual({hex: "#404040"});
  const reloaded = loadWorkbookRuntime(plain.document(), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, resultAgreement: "strict"}, () => {});
  expect(reloaded.status).toBe("loaded"); if (reloaded.status !== "loaded") throw Error(reloaded.message);
  expect(reloaded.runtime.snapshot().cell(id, {row: 2, col: 0})?.format).toBeUndefined();
  expect(reloaded.runtime.snapshot().format(id, {row: 2, col: 0}).format?.textColor).toEqual({hex: "#404040"});
  await runtime.restore(edit.history, "undo"); expect(runtime.snapshot().format(id, {row: 2, col: 0}).format?.textColor).toEqual({hex: "#0563c1"});
});

it("portable formula-link metadata rejects duplicate, outside, nonformula and over-budget positions atomically", async () => {
  const runtime = fixture(), before = runtime.snapshot();
  await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...at, input: '=HYPERLINK("https://example.com","Link")'}, {row: 0, col: 1, input: "Plain"}]});
  const wire = exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, range(0, 0, 0, 1)));
  expect(wire.colorContext?.formulaHyperlinkCells).toEqual([{row: 0, col: 0}]);
  expect(wire.sheet.cells).toHaveLength(2);
  const published = runtime.snapshot();
  for (const positions of [[at, at], [{row: 1, col: 0}], [{row: 0, col: 1}]]) {
    expect(() => importWorkbookRangeDocument({...wire, colorContext: {...wire.colorContext, formulaHyperlinkCells: positions}})).toThrow("Invalid formula hyperlink capture position.");
    expect(runtime.snapshot()).toBe(published);
  }
  expect(() => importWorkbookRangeDocument({...wire, colorContext: {...wire.colorContext, formulaHyperlinkCells: Array.from({length: 100}, () => at)}}, {maxMaterializedCells: 20})).toThrow();
  expect(runtime.snapshot()).toBe(published);
  expect(before.document().sheets[id].cells).toHaveLength(0);
  expect(published.document().sheets[id].cells[0].data.format).toBeUndefined();
  expect(Object.keys(published.document())).not.toContain("formulaHyperlinkCells");
});

it("exposes raw source font0 on retained snapshots without inventing a legacy default", async () => {
  const runtime = fixture({kind: "theme", slot: "dk1", tint: 0.123456789});
  const before = runtime.snapshot();
  expect(before.defaultTextColor).toEqual({kind: "theme", slot: "dk1", tint: 0.123456789});
  await commit(runtime, {kind: "workbook.setColorTheme", expectedColorTheme: before.colorTheme,
    colorTheme: {colors: {...theme.colors, dk1: "#808080"}}});
  expect(runtime.snapshot().defaultTextColor).toEqual({kind: "theme", slot: "dk1", tint: 0.123456789});
  expect(before.colorTheme.colors.dk1).toBe("#404040");
  expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(0);
  const legacy = fixture(null);
  expect(legacy.snapshot().defaultTextColor).toBeUndefined();
  expect(legacy.snapshot().document().defaultTextColor).toBeUndefined();
  expect(legacy.snapshot().document().sheets[id].cells).toHaveLength(0);
  runtime.dispose(); legacy.dispose();
});
