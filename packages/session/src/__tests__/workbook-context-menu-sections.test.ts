import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession, type WorkbookSession} from "../workbook-session";
import {createWorkbookPivotInsertion} from "../runtime";
import {getWorkbookContextMenuReadModel, type WorkbookContextMenuReadModel, type WorkbookContextMenuTarget} from "../workbook-context-menu";
import {contextMenuItem} from "./helpers/context-menu-items";

const id = "sheet-1";
const shape = (model: WorkbookContextMenuReadModel) => model.sections.map(section => [section.id, section.items.map(item => item.id)]);
async function menu(session: WorkbookSession, target: WorkbookContextMenuTarget) {
  const result = await session.prepareContextMenu(id, target);
  if (result.status !== "ready") throw new Error(`Expected a context menu, got ${result.status}`);
  return result.readModel;
}
const clipboard = ["clipboard", ["cut", "copy", "paste"]];
const pasteSpecial = ["pasteSpecial", ["pasteSpecial.values", "pasteSpecial.formula", "pasteSpecial.formats", "pasteSpecial.validation", "pasteSpecial.column-width", "pasteSpecial.dialog"]];
const insert = ["insert", ["row.insertBefore", "row.insertAfter", "column.insertBefore", "column.insertAfter", "cellShift.insert.row", "cellShift.insert.column"]];
const remove = ["delete", ["row.delete", "column.delete", "cellShift.delete.row", "cellShift.delete.column"]];
const clear = ["clear", ["clear.content", "clear.formatting", "clear.all"]];
const fill = ["fill", ["fill.down", "fill.up", "fill.left", "fill.right"]];
const dataTools = ["dataTools", ["trimWhitespace", "removeDuplicates", "dataValidation"]];

it("groups a plain cell menu into Insert, Delete, Clear, Filter, Fill and Data tools sections", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    expect(shape(await menu(session, {kind: "cell", row: 1, col: 1}))).toEqual([
      clipboard, pasteSpecial, insert, remove, clear, ["filter", ["filterByCellValue", "createFilter"]], fill, dataTools,
      ["note", ["note.add"]], ["hyperlink", ["hyperlink.insert"]],
    ]);
  } finally {session.dispose();}
});

it("keeps insert cut and insert copied cells flat after the clipboard section", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.pasteText("1"); session.cutSelection();
    expect(shape(await menu(session, {kind: "cell", row: 4, col: 4}))).toEqual([
      clipboard, ["insertCut", ["insertCut.down", "insertCut.right"]], pasteSpecial, insert, remove, clear,
      ["filter", ["filterByCellValue", "createFilter"]], fill, dataTools, ["note", ["note.add"]], ["hyperlink", ["hyperlink.insert"]],
    ]);
    session.goTo("A1"); session.copySelection();
    expect(shape(await menu(session, {kind: "cell", row: 4, col: 4}))).toEqual([
      clipboard, ["insertCopied", ["insertCopied.down", "insertCopied.right"]], pasteSpecial, insert, remove, clear,
      ["filter", ["filterByCellValue", "createFilter"]], fill, dataTools, ["note", ["note.add"]], ["hyperlink", ["hyperlink.insert"]],
    ]);
  } finally {session.dispose();}
});

it("places the table section after hyperlink in a table cell menu", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.pasteText("Product\tQty\nTea\t2\nCoffee\t3");
    expect((await session.createTableFromReference("A1:B3", true)).ok).toBe(true);
    expect(shape(await menu(session, {kind: "cell", row: 1, col: 1}))).toEqual([
      clipboard, pasteSpecial, insert, remove, clear, ["filter", ["filterByCellValue", "createFilter", "reapplyFilter"]], fill, dataTools,
      ["note", ["note.add"]], ["hyperlink", ["hyperlink.insert"]],
      ["table", ["table.row.insertBefore", "table.row.insertAfter", "table.row.delete", "table.column.insertBefore", "table.column.insertAfter", "table.column.delete"]],
    ]);
  } finally {session.dispose();}
});

it("places the pivot sections last in a pivot value cell menu", async () => {
  const session = createWorkbookSession({rows: 30, cols: 15}, () => {});
  try {
    await session.pasteText("Region\tSales\nNorth\t10\nSouth\t20");
    expect((await session.execute({kind: "pivot.create", name: "Report", sheetId: id, anchor: {row: 5, col: 5},
      source: {kind: "range", sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    const document = session.snapshot().workbook.document(), pivot = document.pivotTables["pivot-1"];
    const total = document.results.pivots["pivot-1"].layout.cells.find(cell => cell.role === "grandTotal")!;
    const model = await menu(session, {kind: "cell", row: pivot.anchor.row + total.offset.row, col: pivot.anchor.col + total.offset.col});
    expect(shape(model)).toEqual([
      clipboard, pasteSpecial, insert, remove, clear, ["filter", ["filterByCellValue", "createFilter"]], fill, dataTools,
      ["note", ["note.add"]], ["hyperlink", ["hyperlink.insert"]],
      ["pivotSelection", ["pivot.select.report", "pivot.select.labels", "pivot.select.values"]], ["pivot", ["pivot.showDetails"]],
    ]);
  } finally {session.dispose();}
});

it("shows Reapply in the filter section of a filtered range with or without criteria", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {});
  try {
    await session.pasteText("Kind\nA\nB"); session.goTo("A2");
    expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId: id, filterId: "default"},
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {}})).status).toBe("committed");
    const withoutCriteria = await menu(session, {kind: "cell", row: 1, col: 0});
    expect(shape(withoutCriteria)).toEqual([
      clipboard, pasteSpecial, insert, remove, clear, ["filter", ["filterByCellValue", "clearFilter", "reapplyFilter"]], fill, dataTools,
      ["note", ["note.add"]], ["hyperlink", ["hyperlink.insert"]],
    ]);
    expect(withoutCriteria.sections.find(section => section.id === "filter")!.items.map(item => [item.id, item.enabled]))
      .toEqual([["filterByCellValue", true], ["clearFilter", true], ["reapplyFilter", false]]);
    expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId: id, filterId: "default"},
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {0: {type: "equals", value: "A"}}})).status).toBe("committed");
    const model = await menu(session, {kind: "cell", row: 1, col: 0});
    expect(shape(model)).toEqual([
      clipboard, pasteSpecial, insert, remove, clear, ["filter", ["filterByCellValue", "clearFilter", "reapplyFilter"]], fill, dataTools,
      ["note", ["note.add"]], ["hyperlink", ["hyperlink.insert"]],
    ]);
    expect(contextMenuItem(model, "reapplyFilter")).toMatchObject({enabled: true, disabledReason: null});
  } finally {session.dispose();}
});

it("keeps hyperlink edit, open and remove in the hyperlink section", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.execute({kind: "cells.annotate", sheetId: id, writes: [{row: 1, col: 1, hyperlink: {kind: "range", sheetId: id, range: {start: {row: 5, col: 5}, end: {row: 5, col: 5}}}}]});
    expect(shape(await menu(session, {kind: "cell", row: 1, col: 1}))).toEqual([
      clipboard, pasteSpecial, insert, remove, clear, ["filter", ["filterByCellValue", "createFilter"]], fill, dataTools,
      ["note", ["note.add"]], ["hyperlink", ["hyperlink.edit", "hyperlink.open", "hyperlink.remove"]],
    ]);
  } finally {session.dispose();}
});

it("keeps row, column and select-all menus flat in their existing order", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    expect(shape(await menu(session, {kind: "row", index: 2}))).toEqual([
      clipboard, ["pasteSpecial", ["pasteSpecial.values", "pasteSpecial.formula", "pasteSpecial.formats", "pasteSpecial.validation", "pasteSpecial.dialog"]],
      ["structure", ["row.insertBefore", "row.insertAfter", "row.delete", "row.hide", "row.show", "row.group", "row.ungroup"]], clear,
    ]);
    expect(shape(await menu(session, {kind: "column", index: 2}))).toEqual([
      clipboard, pasteSpecial,
      ["structure", ["column.insertBefore", "column.insertAfter", "column.delete", "column.hide", "column.show", "column.group", "column.ungroup"]], clear,
    ]);
    expect(shape(await menu(session, {kind: "all"}))).toEqual([clipboard, pasteSpecial, clear]);
  } finally {session.dispose();}
});

it("carries the toolbar filter reason on Create and Clear filter", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {});
  try {
    await session.pasteText("Kind\nA\nB"); session.goTo("A2");
    session.beginEdit("x");
    expect(contextMenuItem(getWorkbookContextMenuReadModel(session.snapshot(), "cell"), "createFilter")).toMatchObject({enabled: false, disabledReason: "editing"});
    session.cancelEdit();
    expect(contextMenuItem(getWorkbookContextMenuReadModel(session.snapshot(), "cell"), "createFilter")).toMatchObject({enabled: true, disabledReason: null});
    await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
    expect(contextMenuItem(await menu(session, {kind: "cell", row: 1, col: 0}), "createFilter")).toMatchObject({enabled: false, disabledReason: "protected"});
    await session.execute({kind: "sheet.unprotect", sheetId: id});
    expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId: id, filterId: "default"},
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {}})).status).toBe("committed");
    session.beginEdit("x");
    expect(contextMenuItem(getWorkbookContextMenuReadModel(session.snapshot(), "cell"), "clearFilter")).toMatchObject({enabled: false, disabledReason: "editing"});
    session.cancelEdit();
    await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
    expect(contextMenuItem(await menu(session, {kind: "cell", row: 1, col: 0}), "clearFilter")).toMatchObject({enabled: false, disabledReason: "protected"});
  } finally {session.dispose();}
});

it("carries the reapply reason on Reapply filter", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {});
  try {
    await session.pasteText("Kind\nA\nB"); session.goTo("A2");
    expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId: id, filterId: "default"},
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {}})).status).toBe("committed");
    expect(contextMenuItem(await menu(session, {kind: "cell", row: 1, col: 0}), "reapplyFilter")).toMatchObject({enabled: false, disabledReason: "noCriteria"});
    expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId: id, filterId: "default"},
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {0: {type: "equals", value: "A"}}})).status).toBe("committed");
    session.beginEdit("x");
    expect(contextMenuItem(getWorkbookContextMenuReadModel(session.snapshot(), "cell"), "reapplyFilter")).toMatchObject({enabled: false, disabledReason: "editing"});
    session.cancelEdit();
    await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
    expect(contextMenuItem(await menu(session, {kind: "cell", row: 1, col: 0}), "reapplyFilter")).toMatchObject({enabled: false, disabledReason: "protected"});
  } finally {session.dispose();}
});

it("places pivot grouping after pivot selection when two groupable row labels are selected", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    await session.pasteText("Region\tSales\nEast\t10\nNorth\t20\nSouth\t30\nWest\t40");
    session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 4, col: 1}}]});
    const insertion = createWorkbookPivotInsertion(session), model = insertion.read();
    if (!model.enabled) throw new Error("Expected an insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    const pivotSheet = session.snapshot().activeSheetId;
    expect(pivotSheet).not.toBe(id);
    session.select(pivotSheet, {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 0}}]});
    expect(shape(getWorkbookContextMenuReadModel(session.snapshot(), "cell"))).toEqual([
      clipboard, pasteSpecial, insert, remove, clear, ["filter", ["filterByCellValue", "createFilter"]], fill, dataTools,
      ["note", ["note.add"]], ["hyperlink", ["hyperlink.insert"]],
      ["pivotSelection", ["pivot.select.report", "pivot.select.labels", "pivot.select.values"]], ["pivotGrouping", ["pivot.group", "pivot.ungroup"]],
    ]);
  } finally {session.dispose();}
});

it("states why each Fill item is unavailable", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    const fillItems = (model: WorkbookContextMenuReadModel) => model.sections.find(section => section.id === "fill")!.items
      .map(({id, enabled, disabledReason}) => [id, enabled, disabledReason]);
    expect(fillItems(await menu(session, {kind: "cell", row: 1, col: 1}))).toEqual([
      ["fill.down", false, "singleCell"], ["fill.up", false, "singleCell"], ["fill.left", false, "singleCell"], ["fill.right", false, "singleCell"]]);
    session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 2}}]});
    expect(fillItems(await menu(session, {kind: "cell", row: 0, col: 1}))).toEqual([
      ["fill.down", false, "singleRow"], ["fill.up", false, "singleRow"], ["fill.left", true, null], ["fill.right", true, null]]);
  } finally {session.dispose();}
});
