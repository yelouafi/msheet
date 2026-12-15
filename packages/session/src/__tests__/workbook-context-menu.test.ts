import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {contextMenuItem, contextMenuItems} from "./helpers/context-menu-items";
const id = "sheet-1";
it("retains multi-area selection inside it and selects targets outside it", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.select(id, {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 2}}, {start: {row: 4, col: 4}, end: {row: 5, col: 5}}]});
  const before = session.snapshot().selection;
  const result = await session.prepareContextMenu(id, {kind: "cell", row: 5, col: 5});
  expect(result.status).toBe("ready"); expect(session.snapshot().selection).toEqual(before);
  expect(session.snapshot().history.undoDepth).toBe(0);
  const outside = await session.prepareContextMenu(id, {kind: "cell", row: 8, col: 8});
  expect(outside.status).toBe("ready"); expect(session.snapshot().selection.activeCell).toEqual({row: 8, col: 8}); session.dispose();
});
it.each(["row", "column"] as const)("retains selected %s bands and exposes the matching structural commands", async kind => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.selectHeader(id, {kind, index: 1}); await session.selectHeader(id, {kind, index: 3}, true);
  const before = session.snapshot().selection;
  const result = await session.prepareContextMenu(id, {kind, index: 2});
  expect(result.status).toBe("ready"); expect(session.snapshot().selection).toEqual(before);
  if (result.status !== "ready") throw new Error("Expected menu");
  const item = result.readModel.sections.flatMap(section => section.items).find(item => item.id === `${kind}.group`)!;
  expect(item.enabled).toBe(true); await session.execute(item.command!);
  expect(session.snapshot().workbook.sheet(id)[kind === "row" ? "rowGroups" : "columnGroups"]).toMatchObject([{start: 1, end: 3}]);
  await session.prepareContextMenu(id, {kind, index: 5});
  expect(session.snapshot().selection.activeCell).toEqual(kind === "row" ? {row: 5, col: 0} : {row: 0, col: 5}); session.dispose();
});
it("commits cell editing before opening and preserves rejected edits", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}); session.beginEdit("=2+3");
  expect((await session.prepareContextMenu(id, {kind: "cell", row: 3, col: 3})).status).toBe("ready");
  expect(session.snapshot().workbook.cell(id, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 5});
  expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 3}); expect(session.snapshot().editing).toBeNull();
  session.beginEdit("changed"); await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 7, col: 7, input: "1"}]});
  const before = session.snapshot().selection;
  expect(await session.prepareContextMenu(id, {kind: "row", index: 5})).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(session.snapshot().selection).toEqual(before); expect(session.snapshot().editing?.input).toBe("changed"); session.dispose();
});
it("does not open after newer navigation supersedes an edit commit", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}); session.beginEdit("hello");
  const opening = session.prepareContextMenu(id, {kind: "row", index: 5}); session.goTo("H8");
  expect(await opening).toMatchObject({status: "rejected", code: "selectionChanged"});
  expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 7}); session.dispose();
});
it("disables protected structural operations and rejects invalid targets", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  const result = await session.prepareContextMenu(id, {kind: "row", index: 2});
  if (result.status !== "ready") throw new Error("Expected menu");
  expect(result.readModel.sections.find(section => section.id === "structure")!.items).toHaveLength(7);
  expect(result.readModel.sections.find(section => section.id === "structure")!.items.every(item => !item.enabled)).toBe(true);
  const before = session.snapshot();
  await expect(session.prepareContextMenu(id, {kind: "cell", row: -1, col: 0})).rejects.toThrow();
  expect(session.snapshot()).toBe(before); session.dispose();
});
it("resolves keyboard menus from axis selection and expands merged cell targets", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.selectHeader(id, {kind: "column", index: 2});
  expect(await session.prepareContextMenu(id, {kind: "selection"})).toMatchObject({status: "ready", readModel: {kind: "column"}});
  await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 4, col: 4}, end: {row: 5, col: 5}}, mode: "all", coveredContent: "reject"});
  await session.prepareContextMenu(id, {kind: "cell", row: 5, col: 5});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 4, col: 4}, ranges: [{start: {row: 4, col: 4}, end: {row: 5, col: 5}}]}); session.dispose();
});
it("exposes hyperlink editing, safe destinations and revision-bound removal", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  let menu = await session.prepareContextMenu(id, {kind: "cell", row: 1, col: 1});
  if (menu.status !== "ready") throw new Error("Expected menu");
  expect(menu.readModel.sections.find(section => section.id === "hyperlink")!.items.map(item => item.id)).toEqual(["hyperlink.insert"]);
  await session.execute({kind: "cells.annotate", sheetId: id, writes: [{row: 1, col: 1, hyperlink: {kind: "range", sheetId: id, range: {start: {row: 5, col: 5}, end: {row: 6, col: 6}}}}]});
  menu = await session.prepareContextMenu(id, {kind: "selection"});
  if (menu.status !== "ready") throw new Error("Expected menu");
  const items = menu.readModel.sections.find(section => section.id === "hyperlink")!.items;
  expect(items.map(item => item.id)).toEqual(["hyperlink.edit", "hyperlink.open", "hyperlink.remove"]);
  expect(items[1].effect).toMatchObject({kind: "openHyperlink", destination: {kind: "internal", sheetId: id, selection: {activeCell: {row: 5, col: 5}}}});
  await session.execute(items[2].command!); expect(session.snapshot().workbook.cell(id, {row: 1, col: 1})?.hyperlink).toBeUndefined();
  await session.undo(); expect(session.snapshot().workbook.cell(id, {row: 1, col: 1})?.hyperlink).toBeTruthy();
  await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  const protectedMenu = await session.prepareContextMenu(id, {kind: "selection"});
  if (protectedMenu.status !== "ready") throw new Error("Expected menu");
  expect(protectedMenu.readModel.sections.find(section => section.id === "hyperlink")!.items.map(item => item.enabled)).toEqual([false, true, false]);
  session.dispose();
});
it.each(["row", "column"] as const)("keeps %s scope when the context pointer is inside a selected axis", async kind => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.selectHeader(id, {kind, index: 1}); await session.selectHeader(id, {kind, index: 3}, true);
    const before = session.snapshot().selection;
    const menu = await session.prepareContextMenu(id, {kind: "cell", row: kind === "row" ? 2 : 5, col: kind === "column" ? 2 : 5});
    expect(menu).toMatchObject({status: "ready", readModel: {kind}});
    expect(session.snapshot().selection).toEqual(before);
    if (menu.status !== "ready") throw Error("Expected menu");
    const items = menu.readModel.sections.flatMap(section => section.items);
    expect(items.find(item => item.id === `${kind}.hide`)?.enabled).toBe(true);
    expect(items.some(item => item.id.startsWith(kind === "row" ? "column." : "row."))).toBe(false);
    expect(items.some(item => item.id === "pasteSpecial.column-width")).toBe(kind === "column");
    const hidden = items.find(item => item.id === `${kind}.hide`)!;
    await session.execute(hidden.command!);
    expect(session.snapshot().workbook.sheet(id)[kind === "row" ? "hiddenRows" : "hiddenColumns"]).toEqual({1: true, 2: true, 3: true});
    await session.undo(); expect(session.snapshot().selection).toEqual(before);
    const outside = await session.prepareContextMenu(id, {kind: "cell", row: 7, col: 7});
    expect(outside).toMatchObject({status: "ready", readModel: {kind: "cell"}});
    expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 7});
  } finally {session.dispose();}
});
it("exposes both axis splices in a cell menu and applies the selected span with undo", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 1, input: "Marker"}]});
    session.goTo("B2:C3"); const before = session.snapshot().workbook.document();
    const menu = await session.prepareContextMenu(id, {kind: "cell", row: 2, col: 2});
    if (menu.status !== "ready") throw Error("Expected menu");
    const items = menu.readModel.sections.flatMap(section => section.items);
    for (const axis of ["row", "column"]) for (const operation of ["insertBefore", "insertAfter", "delete"])
      expect(items.find(item => item.id === `${axis}.${operation}`)?.enabled).toBe(true);
    await session.execute(items.find(item => item.id === "row.insertBefore")!.command!);
    expect(session.snapshot().workbook.cell(id, {row: 3, col: 1})?.input).toBe("Marker");
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  } finally {session.dispose();}
});
it("prepares cell-shift commands and preserves formula references through history", async () => {
  const session = createWorkbookSession({rows: 8, cols: 5}, () => {});
  try {
    await session.pasteText("10\t=A1\n20"); session.goTo("A1"); const before = session.snapshot().workbook.document();
    let menu = await session.prepareContextMenu(id, {kind: "cell", row: 0, col: 0});
    if (menu.status !== "ready") throw Error("Expected cell menu");
    const options = contextMenuItems(menu.readModel, ["cellShift.insert.row", "cellShift.insert.column", "cellShift.delete.row", "cellShift.delete.column"]);
    expect(options.map(item => [item.id, item.enabled])).toEqual([
      ["cellShift.insert.row", true], ["cellShift.insert.column", true],
      ["cellShift.delete.row", true], ["cellShift.delete.column", true],
    ]);
    expect(session.snapshot().workbook.document()).toEqual(before);
    await session.execute(options[0].command!);
    expect(session.snapshot().workbook.cell(id, {row: 0, col: 1})).toMatchObject({input: "=A2", value: {kind: "number", value: 10}});
    menu = await session.prepareContextMenu(id, {kind: "cell", row: 0, col: 0});
    if (menu.status !== "ready") throw Error("Expected cell menu");
    await session.execute(contextMenuItem(menu.readModel, "cellShift.delete.row").command!);
    expect(session.snapshot().workbook.cell(id, {row: 0, col: 0})).toMatchObject({input: "10"});
    expect(session.snapshot().workbook.cell(id, {row: 1, col: 0})).toMatchObject({input: "20"});
    expect(session.snapshot().workbook.cell(id, {row: 0, col: 1})).toMatchObject({input: "=A1", value: {kind: "number", value: 10}});
    await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  } finally {session.dispose();}
});
it("disables overflowing and protected cell shifts in the context menu", async () => {
  const session = createWorkbookSession({rows: 3, cols: 3}, () => {});
  try {
    session.goTo("A3"); await session.pasteText("Keep");
    let menu = await session.prepareContextMenu(id, {kind: "cell", row: 0, col: 0});
    if (menu.status !== "ready") throw Error("Expected cell menu");
    expect(contextMenuItem(menu.readModel, "cellShift.insert.row").enabled).toBe(false);
    await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
    menu = await session.prepareContextMenu(id, {kind: "cell", row: 0, col: 0});
    if (menu.status !== "ready") throw Error("Expected protected cell menu");
    const shifts = contextMenuItems(menu.readModel, ["cellShift.insert.row", "cellShift.insert.column", "cellShift.delete.row", "cellShift.delete.column"]);
    // Every delete-shift entry the model emits, wherever it is grouped.
    const deleteShifts = menu.readModel.sections.flatMap(section => section.items).filter(item => item.id.startsWith("cellShift.delete."));
    expect(deleteShifts.map(item => [item.id, item.enabled])).toEqual([["cellShift.delete.row", false], ["cellShift.delete.column", false]]);
    expect(shifts.find(item => item.id === "cellShift.insert.row")!.enabled).toBe(false);
    // Local insertion is permitted by the workbook; whole-axis permissions
    // must not suppress a non-overflowing partial-cell shift.
    expect(shifts.find(item => item.id === "cellShift.insert.column")!.enabled).toBe(true);
  } finally {session.dispose();}
});
it.each(["navigation", "editing", "disposal"] as const)("rejects menu preparation superseded by %s during cell-shift checks", async change => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  try {
    const menu = session.prepareContextMenu(id, {kind: "cell", row: 1, col: 1});
    expect(session.snapshot().cellShiftAvailability?.status).toBe("checking");
    if (change === "navigation") {session.goTo("C3"); session.goTo("B2");}
    else if (change === "editing") {session.beginEdit(); session.cancelEdit();}
    else session.dispose();
    expect(await menu).toMatchObject({status: "rejected", code: "selectionChanged"});
  } finally {session.dispose();}
});

it("exposes the full paste dialog only when session paste-special data is available", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    const dialogItem = async () => {
      const menu = await session.prepareContextMenu(id, {kind: "cell", row: 4, col: 4});
      if (menu.status !== "ready") throw Error("Expected a context menu");
      return menu.readModel.sections.flatMap(section => section.items).find(item => item.id === "pasteSpecial.dialog");
    };
    expect(await dialogItem()).toMatchObject({enabled: false, disabledReason: "emptyClipboard", command: null, effect: {kind: "openPasteSpecialDialog"}});
    session.goTo("A1"); await session.pasteText("2"); session.copySelection();
    const before = session.snapshot();
    expect(await dialogItem()).toMatchObject({enabled: true, disabledReason: null, command: null, effect: {kind: "openPasteSpecialDialog"}});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().clipboard).toEqual(before.clipboard);
  } finally {session.dispose();}
});

it("exposes duplicate cleanup as a host dialog effect without mutating the captured range", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.pasteText("Name\nTea\nTea"); session.goTo("A1:A3");
    const before = session.snapshot();
    const menu = await session.prepareContextMenu(id, {kind: "cell", row: 1, col: 0});
    expect(menu.status).toBe("ready"); if (menu.status !== "ready") throw Error("Expected menu");
    expect(menu.readModel.sections.flatMap(section => section.items).find(item => item.id === "removeDuplicates"))
      .toEqual({id: "removeDuplicates", enabled: true, command: null, effect: {kind: "openRemoveDuplicatesDialog"}});
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  } finally {session.dispose();}
});
it("exposes table context commands only within visible bounds and guards captured revisions", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "Product"}, {row: 0, col: 1, input: "Qty"}, {row: 1, col: 0, input: "Tea"}]});
  expect((await session.createTableFromReference("A1:B3", true)).ok).toBe(true);
  const table = Object.values(session.snapshot().workbook.tables)[0]!;
  await session.execute({kind: "table.setStyle", tableId: table.id, options: {showHeaderRow: false}});
  const menu = async (row: number) => {
    const result = await session.prepareContextMenu(id, {kind: "cell", row, col: 1});
    if (result.status !== "ready") throw Error("Expected menu");
    return result.readModel.sections.find(section => section.id === "table");
  };
  session.select(id, {activeCell: {row: 0, col: 1}, ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}]});
  expect(await menu(0)).toBeUndefined();
  const before = session.snapshot();
  const section = (await menu(1))!;
  expect(section.items).toHaveLength(6);
  expect(section.items.every(item => item.enabled)).toBe(true);
  const insert = section.items.find(item => item.id === "table.column.insertBefore")!;
  expect(insert.command).toEqual({kind: "session.spliceTableColumns", tableId: table.id, operation: "insert", index: 1, count: 1, expectedRevision: before.workbook.revision});
  expect(session.snapshot().history).toEqual(before.history);
  await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 8, col: 8, input: "outside"}]});
  const changed = session.snapshot().workbook.document();
  expect((await session.execute(insert.command!)).status).toBe("rejected");
  expect(session.snapshot().workbook.document()).toEqual(changed);
  await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  expect((await menu(1))!.items).toHaveLength(6);
  expect((await menu(1))!.items.every(item => !item.enabled)).toBe(true);
  session.dispose();
});
