import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookCellReadModel, getWorkbookCellTextReadModel } from "../workbook-cell-read-model";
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
