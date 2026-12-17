import { expect, it, vi } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookCellReadModel, getWorkbookCellReadModels, getWorkbookCellTextReadModel } from "../workbook-cell-read-model";
const sheetId = "sheet-1", cell = {row: 0, col: 0};

it("reads localized calculated values and conditional formatting from the captured version", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "=1.5*2"}]});
  await session.execute({kind: "cells.format", sheetId, writes: [{...cell, format: {displayFormat: "0.00"}}]});
  await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
    ranges: [{start: cell, end: cell}], condition: {type: "formula", formula: "=A1>2"}, format: {bgColor: "#0000ff"},
  }});
  await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}});
  const captured = session.snapshot(), model = getWorkbookCellReadModel(captured, cell);
  expect(model).toMatchObject({display: {text: "3,00"}, textAlign: "right", isActive: true, isSelected: true,
    cell: {input: "=1.5*2", value: {kind: "number", value: 3}, format: {displayFormat: "0.00", bgColor: "#0000ff"}}});
  await session.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "1"}]});
  expect(getWorkbookCellReadModel(session.snapshot(), cell).cell?.format?.bgColor).toBeUndefined();
  expect(getWorkbookCellReadModel(captured, cell)).toEqual(model);
  expect(Object.isFrozen(model.cell?.format)).toBe(true);
  session.dispose();
});

it("resolves covered cells and exposes full merged selection and editing state", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "Merged"}]});
  await session.execute({kind: "cells.merge", sheetId, range: {start: cell, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"});
  session.select(sheetId, {activeCell: cell, ranges: [{start: cell, end: {row: 1, col: 1}}]});
  session.beginEdit();
  const captured = session.snapshot();
  expect(getWorkbookCellReadModel(captured, {row: 1, col: 1})).toMatchObject({coord: {row: 1, col: 1}, anchor: cell,
    bounds: {topLeft: cell, bottomRight: {row: 1, col: 1}}, isCovered: true, isAnchor: false, isMerged: true,
    isActive: true, isSelected: true, isEditing: true, display: {text: "Merged"}});
  expect(getWorkbookCellReadModel(captured, {row: 2, col: 2})).toMatchObject({isSelected: false, isEditing: false});
  session.cancelEdit(); await session.createSheet("Other");
  expect(getWorkbookCellReadModel(session.snapshot(), cell, sheetId)).toMatchObject({isActive: false, isSelected: false, isEditing: false});
  session.dispose();
});

it("formats stored errors and blank formatting without exposing domain instances", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "=1/0"}]});
  const model = getWorkbookCellReadModel(session.snapshot(), cell);
  expect(model).toMatchObject({display: {text: "#DIV/0!"}, textColor: "#cc0000", cell: {value: {kind: "error", type: "#DIV/0!"}}});
  expect(Object.getPrototypeOf(model.cell!.value)).toBeNull();
  await session.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 2, format: {bgColor: "#ff0000"}}]});
  expect(getWorkbookCellReadModel(session.snapshot(), {row: 2, col: 2})).toMatchObject({cell: {input: "", value: null, format: {bgColor: "#ff0000"}}, display: {text: ""}});
  expect(getWorkbookCellReadModel(session.snapshot(), {row: 3, col: 3}).cell).toBeUndefined();
  expect(() => getWorkbookCellReadModel(session.snapshot(), {row: -1, col: 0})).toThrow(RangeError);
  expect(() => getWorkbookCellReadModel(session.snapshot(), cell, "missing")).toThrow(RangeError);
  session.dispose();
});

it("reads spill results and suppresses hidden table headers without losing their content", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "={1,2}"},
    {row: 3, col: 0, input: "Amount"}, {row: 4, col: 0, input: "9"}]});
  expect(getWorkbookCellReadModel(session.snapshot(), {row: 0, col: 1})).toMatchObject({display: {text: "2"}, cell: {value: {kind: "number", value: 2}}});
  await session.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 3, col: 0}, end: {row: 4, col: 0}});
  await session.execute({kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}});
  expect(getWorkbookCellReadModel(session.snapshot(), {row: 3, col: 0})).toMatchObject({hidden: true, display: {text: ""}, cell: {input: "Amount", value: "Amount"}});
  session.dispose();
});

it("resolves the selected spill child back to its captured anchor extent", async () => {
  const {getWorkbookSelectionSpillReadModel} = await import("../workbook-cell-read-model");
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  expect(getWorkbookSelectionSpillReadModel(session.snapshot())).toBeNull();
  await session.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "={1,2;3,4}"}]});
  session.select(sheetId, {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]});
  const snapshot = session.snapshot();
  expect(getWorkbookSelectionSpillReadModel(snapshot)).toEqual({coord: cell, state: {width: 2, height: 2}});
  await session.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "5"}]});
  expect(getWorkbookSelectionSpillReadModel(session.snapshot())).toBeNull();
  expect(getWorkbookSelectionSpillReadModel(snapshot)?.state).toEqual({width: 2, height: 2});
  session.dispose();
});

it("exposes checkbox toggle availability separately from its value during editing", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: cell, end: cell}],
    condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject"}});
  const before = session.snapshot();
  expect(getWorkbookCellReadModel(before, cell).checkbox).toMatchObject({state: "blank", canToggle: true});
  await session.selectCell(sheetId, {row: 1, col: 1}); session.beginEdit("draft");
  expect(getWorkbookCellReadModel(session.snapshot(), cell).checkbox).toMatchObject({state: "blank", canToggle: false});
  expect(getWorkbookCellReadModel(before, cell).checkbox?.canToggle).toBe(true);
  session.cancelEdit(); expect(getWorkbookCellReadModel(session.snapshot(), cell).checkbox?.canToggle).toBe(true);
  session.dispose();
});


it("reads candidate text with shared display semantics independently of editing", async () => {
  const session = createWorkbookSession({rows: 5, cols: 5}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "1234.5"}]});
  await session.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: cell, end: cell}], format: {displayFormat: "0.00", fontSize: 24}});
  await session.execute({kind: "cells.merge", sheetId, range: {start: cell, end: {row: 0, col: 1}}, mode: "all", coveredContent: "reject"});
  const workbook = session.snapshot().workbook, text = getWorkbookCellTextReadModel(workbook, sheetId, cell);
  const rendered = getWorkbookCellReadModel(session.snapshot(), cell);
  expect(text).toMatchObject({cell: rendered.cell, display: rendered.display, bounds: rendered.bounds,
    textAlign: rendered.textAlign, textColor: rendered.textColor, isCovered: false});
  expect(text.display.text).toBe("1234.50");
  session.beginEdit("draft"); expect(getWorkbookCellTextReadModel(workbook, sheetId, cell)).toEqual(text);
  expect(getWorkbookCellTextReadModel(workbook, sheetId, {row: 0, col: 1})).toMatchObject({isCovered: true, display: text.display, bounds: text.bounds});
  expect(Object.isFrozen(text.cell?.format)).toBe(true); session.dispose();
});

it("publishes content independently of empty display text and number or date formatting", async () => {
  const {getWorkbookPrintReadModel} = await import("../workbook-print-read-model");
  const session = createWorkbookSession({rows: 8, cols: 3}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: '=""'}, {row: 1, col: 0, input: "0"},
      {row: 2, col: 0, input: '={1,""}'}, {row: 5, col: 0, input: "'"},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      {row: 1, col: 0, format: {displayFormat: ";;;"}},
      {row: 3, col: 0, format: {displayFormat: "0.00"}},
      {row: 4, col: 0, format: {displayFormat: "yyyy-mm-dd"}},
    ]})).status).toBe("committed");
    const snapshot = session.snapshot();
    const coords = [{row: 0, col: 0}, {row: 1, col: 0}, {row: 2, col: 1},
      {row: 3, col: 0}, {row: 4, col: 0}, {row: 5, col: 0}];
    expect(coords.map(coord => getWorkbookCellReadModel(snapshot, coord)).map(read =>
      ({hasContent: read.hasContent, text: read.display.text}))).toEqual([
      {hasContent: true, text: ""}, {hasContent: true, text: ""}, {hasContent: true, text: ""},
      {hasContent: false, text: ""}, {hasContent: false, text: ""}, {hasContent: true, text: ""},
    ]);
    expect(snapshot.workbook.cell(sheetId, {row: 5, col: 0})?.value).toBe("");
    const batch = getWorkbookCellReadModels(snapshot, {topLeft: {row: 0, col: 0}, bottomRight: {row: 5, col: 1}});
    expect(batch).toHaveLength(12);
    expect(batch.map(read => read.hasContent)).toEqual([true, false, true, false, true, true, false, false, false, false, true, false]);
    const print = getWorkbookPrintReadModel(snapshot);
    expect(print.sheets).toHaveLength(1);
    expect(print.sheets[0].cells.map(read => ({row: read.row, col: read.col, hasContent: read.hasContent}))).toEqual([
      {row: 0, col: 0, hasContent: true}, {row: 1, col: 0, hasContent: true},
      {row: 2, col: 0, hasContent: true}, {row: 2, col: 1, hasContent: true},
      {row: 3, col: 0, hasContent: false}, {row: 4, col: 0, hasContent: false}, {row: 5, col: 0, hasContent: true},
    ]);
  } finally {session.dispose();}
});

it("publishes the short Date display with a four-digit year for a fractional serial", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    expect(await session.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "44927.5"}]})).toMatchObject({status: "committed"});
    expect(await session.execute({kind: "cells.format", sheetId, writes: [{...cell, format: {displayFormat: "m/d/yyyy"}}]})).toMatchObject({status: "committed"});
    const model = getWorkbookCellReadModel(session.snapshot(), cell);
    expect(model).toMatchObject({display: {text: "1/1/2023"}, cell: {value: {kind: "number", value: 44927.5}, format: {displayFormat: "m/d/yyyy"}}});
  } finally {session.dispose();}
});

it("carries cell projections and current-region caches across presentation commits and matches fresh reads", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.pasteText("Amount\tDouble\n3\t=A2*2\n7\t=A3*2");
    const before = session.snapshot(), bounds = {topLeft: cell, bottomRight: {row: 2, col: 1}};
    const referenceCells = vi.fn(before.workbook.referenceCells);
    const observed = (snapshot: ReturnType<typeof session.snapshot>) => ({...snapshot, workbook: {...snapshot.workbook, referenceCells}});
    const models = getWorkbookCellReadModels(observed(before), bounds);
    const region = before.workbook.currentRegion(sheetId, cell);
    expect(region).toEqual({start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    const stored = before.workbook.cell(sheetId, {row: 1, col: 1});
    referenceCells.mockClear();
    await session.execute({kind: "sheet.setZoom", sheetId, zoom: 110});
    const after = session.snapshot(), zoomed = getWorkbookCellReadModels(observed(after), bounds);
    expect(zoomed).toHaveLength(6);
    expect(zoomed.map(model => model.display.text)).toEqual(["Amount", "Double", "3", "6", "7", "14"]);
    expect(zoomed).toEqual(models);
    expect(referenceCells).not.toHaveBeenCalled();
    expect(after.workbook.currentRegion(sheetId, cell)).toBe(region);
    expect(after.workbook.cell(sheetId, {row: 1, col: 1})).toBe(stored);
    expect(after.workbook.sheet(sheetId).zoom).toBe(110);
    expect(before.workbook.sheet(sheetId).zoom).toBe(100);
    const fresh = createWorkbookSession({rows: 20, cols: 10}, () => {});
    try {
      await fresh.pasteText("Amount\tDouble\n3\t=A2*2\n7\t=A3*2");
      await fresh.execute({kind: "sheet.setZoom", sheetId, zoom: 110});
      expect(zoomed).toEqual(getWorkbookCellReadModels(fresh.snapshot(), bounds));
      expect(after.workbook.currentRegion(sheetId, cell)).toEqual(fresh.snapshot().workbook.currentRegion(sheetId, cell));
    } finally {fresh.dispose();}
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "9"}]});
    expect(getWorkbookCellReadModels(session.snapshot(), bounds).map(model => model.display.text)).toEqual(["Amount", "Double", "9", "18", "7", "14"]);
  } finally {session.dispose();}
});
