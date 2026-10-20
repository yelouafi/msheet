import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookStructuralReadModel, type WorkbookSpliceSelectionCommand} from "../workbook-splice-selection";
const id = "sheet-1";
const command = (axis: WorkbookSpliceSelectionCommand["axis"], operation: WorkbookSpliceSelectionCommand["operation"]): WorkbookSpliceSelectionCommand =>
  ({kind: "session.spliceSelection", axis, operation});

it.each(["row", "column"] as const)("rejects selected hard-limit %s insertion without changing history, redo, selection or native persistence", async axis => {
  const session = createWorkbookSession({rows: axis === "row" ? 1048576 : 5, cols: axis === "column" ? 16384 : 5}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  try {
    expect((await session.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 0, col: 0, input: "first-sale"}, {row: axis === "row" ? 1048575 : 4, col: axis === "column" ? 16383 : 4, input: "last-sale"},
    ]})).status).toBe("committed");
    session.clearHistory();
    expect((await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "committed"}]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "redo-value"}]})).status).toBe("committed");
    const redoDocument = session.snapshot().workbook.document();
    await session.undo(); session.goTo("B2:C3");
    const before = session.snapshot(), document = before.workbook.document(), saved = await adapter.export(document);
    expect(before.history).toMatchObject({undoDepth: 1, redoDepth: 1});
    expect(before.selection.ranges).toEqual([{start: {row: 1, col: 1}, end: {row: 2, col: 2}}]);
    expect(saved.diagnostics).toEqual([]);
    expect(await session.execute(command(axis, "insertBefore"))).toMatchObject({status: "rejected", code: "invalidStructuralEdit",
      message: "Inserting rows/columns would discard existing cells at the end of the sheet."});
    expect(session.snapshot()).toBe(before);
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().workbook.revision).toBe(before.workbook.revision);
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().selection).toBe(before.selection);
    expect(session.snapshot().workbook.document()).toStrictEqual(document);
    const retained = await adapter.export(session.snapshot().workbook.document());
    expect(retained.bytes).toEqual(saved.bytes); expect(retained.diagnostics).toEqual([]);
    const reloaded = await adapter.import(retained.bytes);
    expect(reloaded.diagnostics).toEqual([]); expect(reloaded.document).toEqual(document);
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(redoDocument);
    expect(session.snapshot().history).toMatchObject({undoDepth: 2, redoDepth: 0});
    expect(session.snapshot().workbook.cell(id, {row: 0, col: 0})?.input).toBe("redo-value");
    await session.undo(); await session.undo();
    expect(session.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 2});
    expect(session.snapshot().workbook.cell(id, {row: 0, col: 0})?.input).toBe("first-sale");
    expect(session.snapshot().workbook.cell(id, {row: axis === "row" ? 1048575 : 4, col: axis === "column" ? 16383 : 4})?.input).toBe("last-sale");
  } finally {session.dispose();}
});

it.each((["row", "column"] as const).flatMap(axis => (["insertBefore", "insertAfter", "delete"] as const).map(operation => ({axis, operation}))))(
  "$operation selected $axis bands atomically with exact undo and redo", async ({axis, operation}) => {
    const errors: unknown[] = [], session = createWorkbookSession({rows: 6, cols: 6}, error => errors.push(error));
    await session.pasteText("1\t=A1*2\n3\t=A2*2\n5\t=A3*2\n7\t=A4*2");
    session.goTo("A2:B3"); session.clearHistory();
    const before = session.snapshot();
    expect((await session.execute(command(axis, operation))).status).toBe("committed");
    const after = session.snapshot(), size = operation === "delete" ? 6 : 8;
    expect(after.workbook.sheet(id)[axis === "row" ? "rows" : "columns"]).toBe(size);
    expect(after.history.undoDepth).toBe(1);
    if (axis === "row" && operation === "insertBefore") {
      expect(after.workbook.cell(id, {row: 3, col: 1})?.input).toBe("=A4*2");
      expect(after.workbook.cell(id, {row: 1, col: 0})).toBeUndefined();
      expect(after.selection).toEqual(before.selection);
    }
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().selection).toEqual(after.selection);
    expect(errors).toEqual([]); session.dispose();
  });

it.each(["row", "column"] as const)("rejects insertion after the last %s and retains the selection", async axis => {
  const session = createWorkbookSession({rows: 3, cols: 3}, () => {});
  await session.selectHeader(id, {kind: axis, index: 2});
  const before = session.snapshot();
  const options = getWorkbookStructuralReadModel(before).axes.find(item => item.axis === axis)!.options;
  expect(options[1].enabled).toBe(false);
  expect(await session.execute(command(axis, "insertAfter"))).toMatchObject({status: "rejected", code: "invalidSelectionSplice"});
  expect(session.snapshot()).toBe(before);
  expect((await session.execute(command(axis, "delete"))).status).toBe("committed");
  expect(session.snapshot().selection.activeCell).toEqual(axis === "row" ? {row: 2, col: 0} : {row: 0, col: 2});
  expect(session.snapshot().workbook.sheet(id)).toMatchObject({rows: 3, columns: 3});
  session.dispose();
});

it("captures a queued target and leaves later navigation in place", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  await session.pasteText("before\nsource"); session.goTo("A2");
  const input = command("row", "insertBefore"), pending = session.execute(input);
  Object.assign(input, {axis: "column"}); session.goTo("F6");
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().workbook.cell(id, {row: 2, col: 0})?.value).toBe("source");
  expect(session.snapshot().selection.activeCell).toEqual({row: 6, col: 5});
  expect(session.snapshot().workbook.sheet(id).columns).toBe(8); session.dispose();
});

it("uses the active cell for disjoint selections", async () => {
  const session = createWorkbookSession({rows: 6, cols: 6}, () => {});
  session.select(id, {activeCell: {row: 4, col: 4}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}, {start: {row: 4, col: 4}, end: {row: 4, col: 4}}]});
  const model = getWorkbookStructuralReadModel(session.snapshot()); expect(model.axes.map(axis => axis.count)).toEqual([1, 1]);
  await session.execute(command("row", "insertBefore"));
  expect(session.snapshot().selection).toEqual({activeCell: {row: 4, col: 4}, ranges: [{start: {row: 4, col: 4}, end: {row: 4, col: 4}}]});
  session.dispose();
});

it("allows clearing the entire axis but rejects invalid commands and edits without mutation", async () => {
  const session = createWorkbookSession({rows: 2, cols: 2}, () => {}); session.goTo("A1:B2");
  expect(getWorkbookStructuralReadModel(session.snapshot()).axes).toHaveLength(2);
  expect(getWorkbookStructuralReadModel(session.snapshot()).axes.every(axis => axis.options[2].enabled)).toBe(true);
  const original = session.snapshot();
  expect((await session.execute(command("row", "delete"))).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(id)).toMatchObject({rows: 2, columns: 2});
  await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(original.workbook.document());
  expect(session.snapshot().selection).toEqual(original.selection);
  const before = session.snapshot();
  expect((await session.execute({...command("row", "delete"), operation: "invalid"} as never)).status).toBe("rejected");
  expect(session.snapshot()).toBe(before);
  session.beginEdit(); const editing = session.snapshot();
  expect(getWorkbookStructuralReadModel(editing).axes).toHaveLength(2);
  expect(getWorkbookStructuralReadModel(editing).axes.every(axis => axis.options.every(option => !option.enabled))).toBe(true);
  expect((await session.execute(command("row", "insertBefore"))).status).toBe("rejected");
  expect(session.snapshot()).toBe(editing); session.dispose();
});

it("exposes protected-axis availability and enforces it on execution", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, () => {});
  await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, insertRows: true}}});
  const model = getWorkbookStructuralReadModel(session.snapshot());
  expect(model.axes[0].options.filter(option => option.command.kind === "session.spliceSelection").map(option => option.enabled)).toEqual([true, true, false]);
  expect(model.axes[1].options).toHaveLength(7);
  expect(model.axes[1].options.every(option => !option.enabled)).toBe(true);
  const before = session.snapshot();
  expect((await session.execute(model.axes[1].options[0].command)).status).toBe("rejected");
  expect(session.snapshot()).toBe(before);
  expect((await session.execute(model.axes[0].options[0].command)).status).toBe("committed"); session.dispose();
});

it("expands completion to a merge extended by the splice", async () => {
  const session = createWorkbookSession({rows: 5, cols: 5}, () => {});
  await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "discard"});
  session.select(id, {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 1}}]});
  await session.execute(command("row", "insertBefore"));
  expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 1}}]});
  session.dispose();
});

it("keeps a queued target valid when earlier deletion leaves its fixed-axis slots blank", async () => {
  const session = createWorkbookSession({rows: 5, cols: 5}, () => {}); session.goTo("A5");
  const deletion = session.execute({kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "delete", index: 3, count: 2});
  const operation = session.execute(command("row", "insertBefore"));
  expect((await deletion).status).toBe("committed");
  expect((await operation).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(id)).toMatchObject({rows: 6, columns: 5});
  expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 0});
  session.dispose();
});

it.each(["row", "column"] as const)("retains the entire Insert After %s band crossing the old extent with one exact history entry", async axis => {
  const session = createWorkbookSession({rows: 483, cols: 483}, () => {});
  try {
    session.select(id, {activeCell: axis === "row" ? {row: 299, col: 0} : {row: 0, col: 299}, ranges: [axis === "row"
      ? {start: {row: 299, col: 0}, end: {row: 399, col: 482}}
      : {start: {row: 0, col: 299}, end: {row: 482, col: 399}}]});
    session.clearHistory();
    const before = session.snapshot();
    expect(getWorkbookStructuralReadModel(before).axes.find(item => item.axis === axis)!.options[1].enabled).toBe(true);
    expect((await session.execute(command(axis, "insertAfter"))).status).toBe("committed");
    const after = session.snapshot();
    expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
    expect(after.workbook.sheet(id)).toMatchObject(axis === "row" ? {rows: 584, columns: 483} : {rows: 483, columns: 584});
    expect(after.selection.ranges).toEqual([axis === "row"
      ? {start: {row: 400, col: 0}, end: {row: 500, col: 482}}
      : {start: {row: 0, col: 400}, end: {row: 482, col: 500}}]);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 1});
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().selection).toEqual(after.selection);
  } finally {session.dispose();}
});

it("retains selection and empty history when the cumulative insertion budget fails after private growth", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4, calculationLimits: {maxMaterializedCells: 4}}, () => {});
  try {
    session.goTo("A2"); session.clearHistory(); const before = session.snapshot();
    expect(await session.execute(command("row", "insertBefore"))).toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxMaterializedCells"});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().selection).toBe(before.selection);
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 0});
    expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  } finally {session.dispose();}
});
