import {getWholeAxisSelection} from "../workbook-selection-axes";
import {getWorkbookPasteSpecialReadModel} from "../workbook-paste-special";
import {getWorkbookToolbarMergeReadModel} from "../workbook-toolbar-merges";
import {getWorkbookCellShiftDialogReadModel} from "../workbook-cell-shift-dialog";
import {getWorkbookHeaderResizeReadModel} from "../workbook-header-resize";
import {createWorkbookProtectionCommand} from "../workbook-protection";
import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
const id = "sheet-1";
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
it("formats a header as a column default and its finite twin as cells", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    session.select(id, {activeCell: {row: 0, col: 2}, ranges: [area(0, 2, 19, 2)]});
    await session.formatSelection({bold: true});
    expect(session.snapshot().workbook.document().sheets[id].columnFormats ?? []).toEqual([]);
    expect(session.snapshot().workbook.authoredFormat(id, {row: 19, col: 2})).toEqual({bold: true});
    await session.undo();
    await session.selectHeader(id, {kind: "column", index: 2});
    await session.formatSelection({bold: true});
    expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual([{start: 2, end: 2, format: {bold: true}}]);
  } finally {session.dispose();}
});

it("publishes flag flips at identical coordinates in both directions", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    session.goTo("C1:C20");
    await session.selectHeader(id, {kind: "column", index: 2});
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 19, 2), whole: "columns"}]);
    await session.formatSelection({bold: true});
    expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual([{start: 2, end: 2, format: {bold: true}}]);
    await session.undo();
    session.goTo("C1:C20");
    expect(session.snapshot().selection.ranges).toEqual([area(0, 2, 19, 2)]);
    await session.formatSelection({bold: true});
    expect(session.snapshot().workbook.document().sheets[id].columnFormats ?? []).toEqual([]);
  } finally {session.dispose();}
});

it("keeps a row-spanning block finite for the shift dialog and context menu", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    session.goTo("A5:Z5");
    expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert")).toMatchObject({answer: {kind: "choose"}});
    expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert").options).toHaveLength(4);
    const finite = await session.prepareContextMenu(id, {kind: "selection"});
    expect(finite.status).toBe("ready");
    if (finite.status !== "ready") throw Error(finite.message);
    expect(finite.readModel.kind).toBe("cell");
    await session.selectHeader(id, {kind: "row", index: 4});
    expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert").answer).toMatchObject({kind: "direct", option: {id: "entireRow"}});
    const header = await session.prepareContextMenu(id, {kind: "selection"});
    expect(header.status).toBe("ready");
    if (header.status !== "ready") throw Error(header.message);
    expect(header.readModel.kind).toBe("row");
  } finally {session.dispose();}
});

it("goTo and the name box flag only axis forms and retain finite A1 labels", () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    expect(session.goTo("C:C")).toMatchObject({ok: true, whole: "columns"});
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 19, 2), whole: "columns"}]);
    session.goTo("2:3");
    expect(session.snapshot().selection.ranges).toEqual([{...area(1, 0, 2, 25), whole: "rows"}]);
    session.goTo("C1:C20");
    expect(session.snapshot().selection.ranges).toEqual([area(0, 2, 19, 2)]);
    expect(session.snapshot().recentGoToTargets[0]).toBe("C1:C20");
    session.goTo("A1:Z20");
    expect(session.snapshot().selection.ranges).toEqual([area(0, 0, 19, 25)]);
    expect(session.snapshot().recentGoToTargets[0]).toBe("A1:Z20");
    session.commitNameBoxValue("C:D");
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 19, 3), whole: "columns"}]);
  } finally {session.dispose();}
});

it("restores whole intent through undo and redo", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    await session.formatSelection({bold: true});
    session.goTo("A1"); await session.undo();
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 19, 2), whole: "columns"}]);
    await session.redo();
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 19, 2), whole: "columns"}]);
    await session.formatSelection({bold: true});
    expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual([{start: 2, end: 2, format: {bold: true}}]);
  } finally {session.dispose();}
});

it("pins a whole column after raw row splices and committed grid growth", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    expect((await session.execute({kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 0, count: 2})).status).toBe("committed");
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 21, 2), whole: "columns"}]);
    expect((await session.execute({kind: "sheet.ensureGrid", sheetId: id, rows: 25, cols: 26})).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(id).rows).toBe(25);
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 24, 2), whole: "columns"}]);
  } finally {session.dispose();}
});

it("remembers whole intent across sheet switches", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    await session.createSheet("Second"); session.activateSheet(id);
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 19, 2), whole: "columns"}]);
  } finally {session.dispose();}
});

it("reloads and pins valid flags while dropping invalid flags without dropping the range", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  await session.selectHeader(id, {kind: "row", index: 3});
  const restored = createWorkbookSession({rows: 20, cols: 26}, () => {}, session.captureNavigation());
  try {expect(restored.snapshot().selection.ranges).toEqual([{...area(3, 0, 3, 25), whole: "rows"}]);}
  finally {restored.dispose(); session.dispose();}
  for (const [whole, activeRow] of [["diagonal", 2], ["columns", 2], ["columns", 0]] as const) {
    const next = createWorkbookSession({rows: 20, cols: 26}, () => {}, {activeSheetId: id, selections: {[id]: {activeCell: {row: activeRow, col: 2}, ranges: [{...area(2, 2, 4, 2), whole}]}}});
    try {
      expect(next.snapshot().selection.ranges).toEqual(whole === "diagonal" ? [area(2, 2, 4, 2)] : [{...area(0, 2, 19, 2), whole: "columns"}]);
    } finally {next.dispose();}
  }
});

it("preserves earlier whole areas when extending a finite added cell", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    await session.selectCell(id, {row: 4, col: 4}, false, true); await session.navigate("down", true);
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 19, 2), whole: "columns"}, area(4, 4, 5, 4)]);
  } finally {session.dispose();}
});

it("copies only flagged columns, refuses finite paste twins, and flags paste completion", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    session.goTo("C1:C20"); expect(session.copySelection().status).toBe("copied"); expect(session.snapshot().clipboard?.axis).toBeUndefined();
    await session.selectHeader(id, {kind: "column", index: 2}); expect(session.copySelection().status).toBe("copied");
    expect(session.snapshot().clipboard?.axis).toBe("columns");
    session.goTo("E1:E20");
    expect(await session.pasteClipboard()).toMatchObject({status: "rejected", code: "invalidRangePaste"});
    await session.selectHeader(id, {kind: "column", index: 4});
    // A source default ensures this paste commits rather than completing as unchanged.
    await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 2, input: "source"}]});
    await session.selectHeader(id, {kind: "column", index: 2}); expect(session.copySelection().status).toBe("copied");
    await session.selectHeader(id, {kind: "column", index: 4});
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 4, 19, 4), whole: "columns"}]);
    await session.selectHeader(id, {kind: "column", index: 2});
    await session.selectHeader(id, {kind: "column", index: 3}, false, true); expect(session.copySelection().status).toBe("copied");
    expect(session.snapshot().clipboard?.axis).toBe("columns");
    await session.selectCell(id, {row: 0, col: 2}, false, true); expect(session.copySelection().status).toBe("copied");
    expect(session.snapshot().clipboard?.axis).toBeUndefined();
  } finally {session.dispose();}
});

it("resizes header bands only from flags", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    session.goTo("C1:D20"); expect(getWorkbookHeaderResizeReadModel(session.snapshot()).column).toEqual([]);
    await session.selectHeader(id, {kind: "column", index: 2}); await session.selectHeader(id, {kind: "column", index: 3}, true);
    expect(getWorkbookHeaderResizeReadModel(session.snapshot()).column).toEqual([{start: 2, end: 3}]);
  } finally {session.dispose();}
});

it("recognizes Excel maximum extent once at selection ingress", async () => {
  const session = createWorkbookSession({rows: 1048576, cols: 26}, () => {});
  try {
    session.select(id, {activeCell: {row: 0, col: 2}, ranges: [area(0, 2, 1048575, 2)]});
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 1048575, 2), whole: "columns"}]);
    await session.formatSelection({bold: true});
    expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual([{start: 2, end: 2, format: {bold: true}}]);
  } finally {session.dispose();}
});

it("locks a header default and its finite twin at distinct command extents", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    await session.execute(createWorkbookProtectionCommand(session.snapshot(), {kind: "lockCells", locked: false}));
    expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual([{start: 2, end: 2, format: {locked: false}}]);
    await session.undo(); session.goTo("C1:C20");
    await session.execute(createWorkbookProtectionCommand(session.snapshot(), {kind: "lockCells", locked: false}));
    expect(session.snapshot().workbook.document().sheets[id].columnFormats ?? []).toEqual([]);
    expect(session.snapshot().workbook.authoredFormat(id, {row: 19, col: 2})).toEqual({locked: false});
    await session.execute({kind: "sheet.ensureGrid", sheetId: id, rows: 21, cols: 26});
    expect(session.snapshot().workbook.authoredFormat(id, {row: 20, col: 2})).toBeUndefined();
  } finally {session.dispose();}
});

it("rejects invalid whole flags at trusted selection ingress", () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    const before = session.snapshot();
    expect(() => session.select(id, {activeCell: {row: 2, col: 2}, ranges: [{...area(2, 2, 4, 2), whole: "diagonal" as "columns"}]})).toThrow(RangeError);
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});

it("clears whole defaults per area while finite twins retain defaults", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    await session.selectHeader(id, {kind: "column", index: 2}); await session.formatSelection({bold: true});
    session.goTo("C1:C20"); await session.clearSelection("formatting");
    expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual([{start: 2, end: 2, format: {bold: true}}]);
    expect(session.snapshot().workbook.authoredFormat(id, {row: 19, col: 2})).toEqual({});
    await session.selectHeader(id, {kind: "column", index: 2}); await session.clearSelection("formatting");
    expect(session.snapshot().workbook.document().sheets[id].columnFormats ?? []).toEqual([]);
  } finally {session.dispose();}
});

it("sets context header flags instead of keeping finite twins and preserves retained areas", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    session.goTo("C1:C20"); await session.prepareContextMenu(id, {kind: "column", index: 2});
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 19, 2), whole: "columns"}]);
    await session.selectHeader(id, {kind: "column", index: 4}, false, true);
    await session.prepareContextMenu(id, {kind: "column", index: 2});
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 19, 2), whole: "columns"}, {...area(0, 4, 19, 4), whole: "columns"}]);
    session.goTo("A5:Z5"); await session.prepareContextMenu(id, {kind: "row", index: 4});
    expect(session.snapshot().selection.ranges).toEqual([{...area(4, 0, 4, 25), whole: "rows"}]);
    session.goTo("A1:Z20"); await session.prepareContextMenu(id, {kind: "all"});
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 0, 19, 25), whole: "sheet"}]);
  } finally {session.dispose();}
});

it("pins after every splice in a batch and keeps the finite axis rebased", async () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "delete", index: 0, count: 2},
      {kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 0, count: 3},
      {kind: "sheet.spliceAxis", sheetId: id, axis: "column", operation: "insert", index: 0, count: 1},
    ]})).status).toBe("committed");
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 3, 22, 3), whole: "columns"}]);
  } finally {session.dispose();}
});

it("records sheet intent when a header band covers the maximum column extent", async () => {
  const session = createWorkbookSession({rows: 2, cols: 16384}, () => {});
  try {
    await session.selectHeader(id, {kind: "column", index: 0});
    await session.selectHeader(id, {kind: "column", index: 16383}, true);
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 1, col: 16383}, whole: "sheet"}]);
    const copied = session.copySelection();
    expect(copied.status).toBe("copied");
    if (copied.status !== "copied") throw Error(copied.message);
    expect(copied.clipboard.axis).toBe("sheet");
  } finally {session.dispose();}
});

it("pins trusted whole ranges before checking active-cell membership", () => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    session.select(id, {activeCell: {row: 0, col: 2}, ranges: [{start: {row: 2, col: 2}, end: {row: 4, col: 2}, whole: "columns"}]});
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 2}, whole: "columns"}]);
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 2});
  } finally {session.dispose();}
});


it.each(["formats", "values", "column-width"] as const)("retains column intent after Paste Special %s and formats the destination default", async mode => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    session.goTo("C1"); await session.pasteText("7");
    await session.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 2, size: 123}]});
    await session.selectHeader(id, {kind: "column", index: 2});
    await session.formatSelection({italic: true});
    expect(session.copySelection().status).toBe("copied");
    await session.selectHeader(id, {kind: "column", index: 4});
    expect((await session.pasteSpecial({mode, operation: "none", skipBlanks: false, transpose: false})).status).toBe("committed");
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 4}, end: {row: 19, col: 4}, whole: "columns"}]);
    expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual(mode === "formats"
      ? [{start: 2, end: 2, format: {italic: true}}, {start: 4, end: 4, format: {italic: true}}]
      : [{start: 2, end: 2, format: {italic: true}}]);
    expect(session.snapshot().workbook.document().sheets[id].cells).toHaveLength(mode === "values" ? 2 : 1);
    await session.formatSelection({bold: true});
    expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual(
      [{start: 2, end: 2, format: {italic: true}}, {start: 4, end: 4, format: mode === "formats" ? {italic: true, bold: true} : {bold: true}}]);
  } finally {session.dispose();}
});

it("treats mixed header and finite areas as cells for context and insert/delete choices", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.selectHeader(id, {kind: "row", index: 4});
    await session.selectCell(id, {row: 6, col: 4}, false, true);
    expect(session.snapshot().selection.ranges).toEqual([
      {start: {row: 4, col: 0}, end: {row: 4, col: 9}, whole: "rows"},
      {start: {row: 6, col: 4}, end: {row: 6, col: 4}},
    ]);
    expect(getWholeAxisSelection(session.snapshot().selection.ranges)).toEqual({rows: false, columns: false});
    expect(getWholeAxisSelection([{start: {row: 0, col: 2}, end: {row: 19, col: 2}, whole: "columns"},
      {start: {row: 6, col: 4}, end: {row: 6, col: 4}}])).toEqual({rows: false, columns: false});
    const menu = await session.prepareContextMenu(id, {kind: "selection"});
    expect(menu.status).toBe("ready");
    if (menu.status !== "ready") throw Error(menu.message);
    expect(menu.readModel.kind).toBe("cell");
    for (const mode of ["insert", "delete"] as const) {
      const model = getWorkbookCellShiftDialogReadModel(session.snapshot(), mode);
      expect(model.answer).toEqual({kind: "choose"});
      expect(model.options).toHaveLength(4);
    }
  } finally {session.dispose();}
});

it("pins between a row insert and a lane shift in one batch", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 0, count: 2},
      {kind: "range.shiftCells", sheetId: id, axis: "column", operation: "insert", range: {start: {row: 0, col: 2}, end: {row: 0, col: 2}}},
    ]})).status).toBe("committed");
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 21, col: 3}, whole: "columns"}]);
  } finally {session.dispose();}
});

it("tiles Paste Special across a finite grid-spanning row but uses one tile for its header twin", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.pasteText("1\t2"); expect(session.copySelection().status).toBe("copied");
    session.goTo("A4:J4");
    expect(getWorkbookPasteSpecialReadModel(session.snapshot()).rangeSummary).toEqual({source: "A1:B1", target: "A4:J4"});
    expect((await session.pasteSpecial({mode: "values", operation: "none", skipBlanks: false, transpose: false})).status).toBe("committed");
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 3, col: 0}, end: {row: 3, col: 9}}]);
    expect(session.snapshot().selection.ranges[0]).not.toHaveProperty("whole");
    expect(session.snapshot().workbook.cell(id, {row: 3, col: 9})?.input).toBe("2");
    await session.selectHeader(id, {kind: "row", index: 5});
    expect(getWorkbookPasteSpecialReadModel(session.snapshot()).rangeSummary).toEqual({source: "A1:B1", target: "A6:B6"});
    expect((await session.pasteSpecial({mode: "values", operation: "none", skipBlanks: false, transpose: false})).status).toBe("committed");
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 5, col: 0}, end: {row: 5, col: 1}}]);
    expect(session.snapshot().workbook.cell(id, {row: 5, col: 9})).toBeUndefined();
  } finally {session.dispose();}
});

it("projects whole selection ranges out of runtime merge commands", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    const model = getWorkbookToolbarMergeReadModel(session.snapshot());
    expect(model.options).toHaveLength(3);
    expect(model.options[0].command).toEqual({kind: "cells.merge", sheetId: id,
      range: {start: {row: 0, col: 2}, end: {row: 19, col: 2}}, mode: "all", coveredContent: "reject"});
    expect(model.options[0].command?.range).not.toHaveProperty("whole");
  } finally {session.dispose();}
});
