import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
it.each(["reference", "namedRange"] as const)("resolves %s validation choices into an executable current overlay", async kind => {
  const session = createWorkbookSession({rows: 4, cols: 5}, error => {throw error;}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "Open"}, {row: 1, col: 4, input: "Closed"}]});
    await session.execute({kind: "name.setRange", name: "Statuses", sheetId, start: {row: 0, col: 4}, end: {row: 1, col: 4}});
    const source = kind === "reference" ? {kind, formula: "=$E$1:$E$2"} : {kind, name: "Statuses"};
    expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: true, invalidBehavior: "reject",
      condition: {kind: "list", source, ...(kind === "reference" ? {formulaAnchor: {row: 0, col: 0}} : {})},
    }})).status).toBe("committed");
    const captured = session.snapshot(), viewport = {width: 600, height: 300, scrollLeft: 0, scrollTop: 0};
    const model = createWorkbookGridFrame(captured, viewport).validationControl!;
    expect(model.readModel.options.map(option => option.label)).toEqual(["Open", "Closed"]);
    expect((await session.execute(model.readModel.options[0].command)).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("Open");
    expect(createWorkbookGridFrame(captured, viewport).validationControl).toEqual(model);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(captured.workbook.document());
  } finally {session.dispose();}
});

it("positions validation choices beside merged/frozen cells and clamps the menu away from scrollbars", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = "sheet-1";
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 3, col: 0}, end: {row: 3, col: 1}}],
    allowBlank: true, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: Array.from({length: 20}, (_, i) => String(i))}}}});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});
  await session.selectCell(sheetId, {row: 3, col: 0});
  const viewport = {width: 600, height: 300, scrollLeft: 50, scrollTop: 12};
  const output = createWorkbookGridFrame(session.snapshot(), viewport), model = output.validationControl!;
  expect(model.paneRect).toMatchObject({left: 0, width: 123}); expect(model.buttonRect.left).toBe(101);
  expect(model.menuRect.left).toBeGreaterThanOrEqual(0); expect(model.menuRect.top).toBeGreaterThanOrEqual(0);
  expect(model.menuRect.left + model.menuRect.width).toBeLessThanOrEqual(output.scrollbarModel.vertical!.track.left - output.frame.renderTransaction.sheetSurfaceRect.left);
  expect(model.menuRect.top + model.menuRect.maxHeight).toBeLessThanOrEqual(output.scrollbarModel.horizontal!.track.top - output.frame.renderTransaction.sheetSurfaceRect.top);
  await session.selectCell(sheetId, {row: 3, col: 1});
  expect(createWorkbookGridFrame(session.snapshot(), {...viewport, scrollTop: 500}).validationControl).toBeNull();
  session.beginEdit("draft"); expect(createWorkbookGridFrame(session.snapshot(), viewport).validationControl).toBeNull();
  session.cancelEdit();
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 3, col: 0}, end: {row: 3, col: 1}}, mode: "all", coveredContent: "discard"});
  await session.execute({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: 200}, {index: 1, size: 30}]});
  const merged = createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 10}).validationControl!;
  expect(merged.readModel.bounds.bottomRight).toEqual({row: 3, col: 1});
  expect(merged.paneRect.left).toBe(200); expect(merged.buttonRect.left).toBe(21);
  session.dispose();
});

it("places non-list help for visible edge cells and hides it after scrolling or editing", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = "sheet-1";
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 0, col: 5}, end: {row: 0, col: 5}}],
    allowBlank: true, invalidBehavior: "reject", condition: {kind: "boolean"}, inputMessage: {message: "Use TRUE or FALSE"}}});
  await session.selectCell(sheetId, {row: 0, col: 5});
  const viewport = {width: 600, height: 300, scrollLeft: 0, scrollTop: 0};
  const frame = createWorkbookGridFrame(session.snapshot(), viewport), model = frame.validationControl!;
  expect(model.readModel.kind).toBe("inputHelp");
  expect(model.messageRect.left).toBeGreaterThanOrEqual(0);
  expect(model.messageRect.left + model.messageRect.width).toBeLessThanOrEqual(frame.scrollbarModel.vertical!.track.left - frame.frame.renderTransaction.sheetSurfaceRect.left);
  expect(createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 900}).validationControl).toBeNull();
  session.beginEdit("TRUE"); expect(createWorkbookGridFrame(session.snapshot(), viewport).validationControl).toBeNull();
  session.dispose();
});
