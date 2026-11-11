import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookSession} from "../workbook-session";
import {captureWorkbookClipboard, captureWorkbookFormatting, getWorkbookInsertCopiedReadModel, getWorkbookInsertCutReadModel} from "../workbook-clipboard";
import {getWorkbookPageLayoutReadModel} from "../workbook-print-read-model";
import {parseTSV} from "../clipboard-text";
const id = "sheet-1", Y = {bgColor: "#ffff00"}, B = {bgColor: "#0000ff"};
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
async function fixture() {
  const session = createWorkbookSession({rows: 100, cols: 26}, () => {});
  expect((await session.execute({kind: "cells.formatRanges", sheetId: id, ranges: [area(0, 2, 1048575, 2)], format: Y})).status).toBe("committed");
  expect((await session.execute({kind: "cells.formatRanges", sheetId: id, ranges: [area(3, 0, 3, 16383)], format: B})).status).toBe("committed");
  expect((await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 2, input: "c2"}]})).status).toBe("committed");
  return session;
}
it("K3 tiles whole-column copy across E:F in one history entry and undo restores the exact export", async () => {
  const session = await fixture();
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    const copied = session.copySelection();
    expect(copied.status).toBe("copied");
    if (copied.status !== "copied") throw Error(copied.message);
    expect(copied.clipboard).toMatchObject({axis: "columns", range: area(0, 2, 99, 2), rows: 100, cols: 1});
    const text = parseTSV(copied.text); expect(text).toHaveLength(100); expect(text[1]).toEqual(["c2"]);
    await session.selectHeader(id, {kind: "column", index: 4});
    await session.selectHeader(id, {kind: "column", index: 5}, true);
    expect(getWorkbookInsertCopiedReadModel(session.snapshot()).options.map(option => option.enabled)).toEqual([false, false]);
    const before = session.snapshot().workbook.document(), depth = session.snapshot().history.undoDepth;
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().workbook.cell(id, {row: 1, col: 4})?.value).toBe("c2");
    expect(session.snapshot().workbook.cell(id, {row: 1, col: 5})?.value).toBe("c2");
    expect(session.snapshot().workbook.authoredFormat(id, {row: 9, col: 4})).toEqual(Y);
    expect(session.snapshot().workbook.authoredFormat(id, {row: 9, col: 5})).toEqual(Y);
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 4, 99, 5), whole: "columns"}]);
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});
it("tiles rows, selects whole destination rows, and uses selection top-left instead of the active cell", async () => {
  const session = await fixture();
  try {
    await session.selectHeader(id, {kind: "row", index: 3}); session.copySelection();
    session.goTo("8:9");
    session.select(id, {...session.snapshot().selection, activeCell: {row: 8, col: 10}});
    const before = session.snapshot().workbook.document(), depth = session.snapshot().history.undoDepth;
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().workbook.document().sheets[id].rowFormats).toEqual([{start: 3, end: 3, format: B}, {start: 7, end: 8, format: B}]);
    expect(session.snapshot().selection.ranges).toEqual([{...area(7, 0, 8, 25), whole: "rows"}]);
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  } finally {session.dispose();}
});
it("keeps unflagged cut, format-painter and multi-area captures finite while select-all captures sheet intent", async () => {
  const session = await fixture();
  try {
    const snapshot = session.snapshot().workbook, selection = {activeCell: {row: 0, col: 2}, ranges: [area(0, 2, 99, 2)]};
    const cut = captureWorkbookClipboard(snapshot, id, selection, "cut"), paint = captureWorkbookFormatting(snapshot, id, selection);
    const multi = captureWorkbookClipboard(snapshot, id, {...selection, ranges: [area(0, 2, 99, 2), area(0, 5, 99, 5)]});
    for (const result of [cut, paint, multi]) {
      expect(result.status).toBe("captured");
      if (result.status !== "captured") throw Error(result.message);
      expect(result.source.captures).toHaveLength(result === multi ? 2 : 1);
      expect(result.source.captures.map(source => source.axis)).toEqual(result === multi ? [undefined, undefined] : [undefined]);
    }
    await session.selectHeader(id, {kind: "all"}); session.copySelection();
    expect(session.snapshot().clipboard).toMatchObject({axis: "sheet", rows: 100, cols: 26});
    expect(getWorkbookInsertCopiedReadModel(session.snapshot()).options.map(option => option.enabled)).toEqual([false, false]);
  } finally {session.dispose();}
});
it("carries imported axis intent, pastes at an edge cell and rejects an interior active cell", async () => {
  const source = await fixture(), destination = createWorkbookSession({rows: 100, cols: 26}, () => {});
  try {
    await source.selectHeader(id, {kind: "column", index: 2}); source.copySelection();
    const exported = source.exportClipboardDocuments();
    expect(exported).toHaveLength(1);
    if (!exported) throw Error("Expected export");
    await destination.selectCell(id, {row: 0, col: 7});
    expect((await destination.pasteClipboardDocuments(JSON.parse(JSON.stringify(exported)))).status).toBe("committed");
    expect(destination.snapshot().selection.ranges).toEqual([{...area(0, 7, 99, 7), whole: "columns"}]);
    expect(destination.snapshot().workbook.authoredFormat(id, {row: 3, col: 7})).toEqual(B);
    await source.selectCell(id, {row: 4, col: 9});
    const before = source.snapshot().workbook.document();
    expect(await source.pasteClipboard()).toMatchObject({status: "rejected", code: "invalidRangePaste"});
    expect(source.snapshot().workbook.document()).toEqual(before);
  } finally {source.dispose(); destination.dispose();}
});
it("K9d default print region follows the existing explicit-format used range", async () => {
  const session = await fixture();
  try {
    expect((await session.execute({kind: "cells.formatRanges", sheetId: id, ranges: [area(500, 0, 500, 16383)], format: B})).status).toBe("committed");
    await session.selectHeader(id, {kind: "column", index: 2}); session.copySelection();
    await session.execute({kind: "sheet.create", name: "Destination"}); await session.selectCell("sheet-2", {row: 0, col: 7});
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 7, 500, 7), whole: "columns"}]);
    expect(getWorkbookPageLayoutReadModel(session.snapshot()).regions).toEqual([{topLeft: {row: 1, col: 7}, bottomRight: {row: 500, col: 7}}]);
  } finally {session.dispose();}
});


it("keeps a finite selection spanning the two-column grid finite", async () => {
  const session = createWorkbookSession({rows: 2, cols: 2}, () => {});
  try {
    expect((await session.pasteText("A1\tB1")).status).toBe("committed");
    session.goTo("A1:B1");
    expect(session.copySelection()).toMatchObject({status: "copied", clipboard: {range: area(0, 0, 0, 1)}});
    expect(session.snapshot().clipboard?.axis).toBeUndefined();
    session.goTo("B2");
    expect(await session.pasteClipboard()).toMatchObject({status: "committed"});
    expect(session.snapshot().selection.ranges).toEqual([area(1, 1, 1, 2)]);
    expect(session.snapshot().workbook.cell(id, {row: 1, col: 1})?.value).toBe("A1");
    expect(session.snapshot().workbook.cell(id, {row: 1, col: 2})?.value).toBe("B1");
    expect(session.snapshot().workbook.sheet(id)).toMatchObject({rows: 2, columns: 3});
  } finally {session.dispose();}
});


it.each([
  ["row into columns", "row", 3, "column", 0],
  ["column into rows", "column", 2, "row", 0],
  ["sheet into columns", "all", 0, "column", 0],
] as const)("refuses mismatched selection kinds: %s without publishing", async (_label, sourceKind, index, targetKind, targetIndex) => {
  const session = await fixture();
  try {
    await session.selectHeader(id, sourceKind === "all" ? {kind: "all"} : {kind: sourceKind, index});
    expect(session.copySelection().status).toBe("copied");
    expect((await session.execute({kind: "sheet.create", name: "Destination"})).status).toBe("committed");
    await session.selectHeader("sheet-2", {kind: targetKind, index: targetIndex});
    const before = session.snapshot(), documentBefore = before.workbook.document();
    expect(await session.pasteClipboard()).toMatchObject({status: "rejected", code: "invalidRangePaste",
      message: "Axis paste must start at the worksheet edge."});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().workbook.document()).toEqual(documentBefore);
    expect(session.snapshot().selection).toBe(before.selection);
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});

it.each(["header", "interior active cell"])("K3 imported columns tile E:F with %s and exact one-entry undo/redo", async mode => {
  const source = await fixture(), destination = createWorkbookSession({rows: 100, cols: 26}, () => {});
  try {
    await source.selectHeader(id, {kind: "column", index: 2});
    expect(source.copySelection().status).toBe("copied");
    const exported = JSON.parse(JSON.stringify(source.exportClipboardDocuments()));
    expect(exported).toHaveLength(1);
    if (mode === "header") {
      await destination.selectHeader(id, {kind: "column", index: 4});
      await destination.selectHeader(id, {kind: "column", index: 5}, true);
    } else {
      destination.goTo("E:F");
      destination.select(id, {...destination.snapshot().selection, activeCell: {row: 8, col: 5}});
    }
    const before = destination.snapshot().workbook.document(), depth = destination.snapshot().history.undoDepth;
    expect((await destination.pasteClipboardDocuments(exported)).status).toBe("committed");
    expect(destination.snapshot().workbook.cell(id, {row: 1, col: 4})?.value).toBe("c2");
    expect(destination.snapshot().workbook.cell(id, {row: 1, col: 5})?.value).toBe("c2");
    expect(destination.snapshot().workbook.authoredFormat(id, {row: 9, col: 4})).toEqual(Y);
    expect(destination.snapshot().workbook.authoredFormat(id, {row: 9, col: 5})).toEqual(Y);
    expect(destination.snapshot().selection).toEqual({activeCell: {row: 0, col: 4}, ranges: [{...area(0, 4, 99, 5), whole: "columns"}]});
    expect(destination.snapshot().history.undoDepth).toBe(depth + 1);
    const after = destination.snapshot().workbook.document();
    expect((await destination.undo())?.status).toBe("committed");
    expect(destination.snapshot().workbook.document()).toEqual(before);
    expect((await destination.redo())?.status).toBe("committed");
    expect(destination.snapshot().workbook.document()).toEqual(after);
  } finally {source.dispose(); destination.dispose();}
});

it("retains column intent through a source sheet rename and writes the H run", async () => {
  const session = await fixture();
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    expect(session.copySelection().status).toBe("copied");
    expect((await session.execute({kind: "sheet.rename", sheetId: id, name: "Renamed"})).status).toBe("committed");
    expect(session.snapshot().clipboard?.axis).toBe("columns");
    await session.selectCell(id, {row: 0, col: 7});
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual([
      {start: 2, end: 2, format: Y}, {start: 7, end: 7, format: Y}]);
    expect(session.snapshot().workbook.authoredFormat(id, {row: 9, col: 7})).toEqual(Y);
  } finally {session.dispose();}
});

it("copies two columns once into a nonmultiple E:G selection and selects E:F", async () => {
  const session = await fixture();
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    await session.selectHeader(id, {kind: "column", index: 3}, true);
    expect(session.copySelection().status).toBe("copied");
    session.goTo("E:G");
    session.select(id, {...session.snapshot().selection, activeCell: {row: 9, col: 6}});
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 4, 99, 5), whole: "columns"}]);
    expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual([
      {start: 2, end: 2, format: Y}, {start: 4, end: 4, format: Y}]);
    expect(session.snapshot().workbook.cell(id, {row: 1, col: 4})?.value).toBe("c2");
    expect(session.snapshot().workbook.cell(id, {row: 1, col: 6})).toBeUndefined();
  } finally {session.dispose();}
});

it.each(["header", "interior active cell"])("axis cut %s moves sparsely with whole selection and exact one-entry undo/redo", async mode => {
  const session = await fixture();
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    expect(session.cutSelection()).toMatchObject({status: "cut", clipboard: {mode: "cut", axis: "columns", range: area(0, 2, 99, 2)}});
    expect(getWorkbookInsertCutReadModel(session.snapshot()).options.map(option => option.enabled)).toEqual([false, false]);
    await session.selectHeader(id, {kind: "column", index: 5});
    if (mode === "interior active cell") session.select(id, {...session.snapshot().selection, activeCell: {row: 6, col: 5}});
    const before = session.snapshot(), depth = before.history.undoDepth, beforeDocument = before.workbook.document();
    expect((await session.pasteClipboard()).status).toBe("committed");
    const after = session.snapshot(), afterDocument = after.workbook.document();
    expect(after.workbook.cell(id, {row: 1, col: 5})?.value).toBe("c2");
    expect(after.workbook.authoredFormat(id, {row: 9, col: 5})).toEqual(Y);
    expect(after.workbook.authoredFormat(id, {row: 9, col: 2})).toBeUndefined();
    expect(afterDocument.sheets[id].cells).toHaveLength(1);
    expect(after.selection).toEqual({activeCell: {row: 0, col: 5}, ranges: [{...area(0, 5, 99, 5), whole: "columns"}]});
    expect(after.clipboard).toBeNull(); expect(after.history.undoDepth).toBe(depth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(beforeDocument); expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(afterDocument); expect(session.snapshot().selection).toEqual(after.selection);
  } finally {session.dispose();}
});
it("axis cut refuses mismatched row selection and interior cell without publication, then accepts F1", async () => {
  const session = await fixture();
  try {
    await session.selectHeader(id, {kind: "column", index: 2}); session.cutSelection();
    await session.selectHeader(id, {kind: "row", index: 0});
    const before = session.snapshot();
    expect(await session.pasteClipboard()).toMatchObject({status: "rejected", code: "invalidRangePaste", message: "Axis paste must start at the worksheet edge."});
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().selection).toBe(before.selection);
    await session.selectCell(id, {row: 4, col: 5});
    const interior = session.snapshot();
    expect(await session.pasteClipboard()).toMatchObject({status: "rejected", code: "invalidRangeMove", message: "Axis paste must start at the worksheet edge."});
    expect(session.snapshot().workbook).toBe(interior.workbook); expect(session.snapshot().selection).toBe(interior.selection);
    await session.selectCell(id, {row: 0, col: 5});
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual([{start: 5, end: 5, format: Y}]);
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 5, 99, 5), whole: "columns"}]);
  } finally {session.dispose();}
});
it("P-CS2 axis cut pastes once into E:F and uses E even with an interior active cell", async () => {
  const session = await fixture();
  try {
    await session.selectHeader(id, {kind: "column", index: 2}); session.cutSelection();
    session.goTo("E:F"); session.select(id, {...session.snapshot().selection, activeCell: {row: 6, col: 5}});
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().workbook.authoredFormat(id, {row: 9, col: 4})).toEqual(Y);
    expect(session.snapshot().workbook.authoredFormat(id, {row: 9, col: 5})).toBeUndefined();
    expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual([{start: 4, end: 4, format: Y}]);
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 4, 99, 4), whole: "columns"}]);
  } finally {session.dispose();}
});
it("dragged grid-spanning cut remains finite and preserves source column ownership", async () => {
  const session = await fixture();
  try {
    session.select(id, {activeCell: {row: 0, col: 2}, ranges: [area(0, 2, 99, 2)]});
    session.cutSelection(); expect(session.snapshot().clipboard?.axis).toBeUndefined();
    await session.selectCell(id, {row: 0, col: 5}); expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().workbook.authoredFormat(id, {row: 9, col: 2})).toEqual(Y);
    expect(session.snapshot().workbook.document().sheets[id].columnFormats).toEqual([{start: 2, end: 2, format: Y}]);
    expect(session.snapshot().selection.ranges).toEqual([area(0, 5, 99, 5)]);
  } finally {session.dispose();}
});
it("cross-workbook export of an axis cut pastes as an axis copy", async () => {
  const source = await fixture(), target = createWorkbookSession({rows: 100, cols: 26}, () => {});
  try {
    await source.selectHeader(id, {kind: "column", index: 2}); source.cutSelection();
    const before = source.snapshot().workbook.document(), exported = JSON.parse(JSON.stringify(source.exportClipboardDocuments()));
    expect(exported).toHaveLength(1); expect(exported[0].axis).toBe("columns");
    await target.selectCell(id, {row: 0, col: 7});
    expect((await target.pasteClipboardDocuments(exported)).status).toBe("committed");
    expect(target.snapshot().workbook.document().sheets[id].columnFormats).toEqual([{start: 7, end: 7, format: Y}]);
    expect(target.snapshot().workbook.cell(id, {row: 1, col: 7})?.value).toBe("c2");
    expect(target.snapshot().selection.ranges).toEqual([{...area(0, 7, 99, 7), whole: "columns"}]);
    expect(source.snapshot().workbook.document()).toEqual(before);
    expect(source.snapshot().workbook.authoredFormat(id, {row: 9, col: 2})).toEqual(Y);
  } finally {source.dispose(); target.dispose();}
});

it("row-header cut moves magenta row 12 to row 15 with whole rows selection and exact one-entry undo", async () => {
  const session = await fixture(), magenta = {bgColor: "#ff00ff"};
  try {
    expect((await session.execute({kind: "cells.formatRanges", sheetId: id, ranges: [area(11, 0, 11, 16383)], format: magenta})).status).toBe("committed");
    await session.selectHeader(id, {kind: "row", index: 11});
    expect(session.cutSelection()).toMatchObject({status: "cut", clipboard: {mode: "cut", axis: "rows", range: area(11, 0, 11, 25)}});
    await session.selectHeader(id, {kind: "row", index: 14});
    const before = session.snapshot(), documentBefore = before.workbook.document();
    expect((await session.pasteClipboard()).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.document().sheets[id].rowFormats).toEqual([{start: 3, end: 3, format: B}, {start: 14, end: 14, format: magenta}]);
    expect([after.workbook.authoredFormat(id, {row: 11, col: 0}), after.workbook.authoredFormat(id, {row: 11, col: 2}),
      after.workbook.authoredFormat(id, {row: 14, col: 0}), after.workbook.authoredFormat(id, {row: 14, col: 5})]).toEqual([undefined, Y, magenta, magenta]);
    expect(after.workbook.document().sheets[id].cells).toHaveLength(1);
    expect(after.selection).toEqual({activeCell: {row: 14, col: 0}, ranges: [{...area(14, 0, 14, 25), whole: "rows"}]});
    expect(after.clipboard).toBeNull();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect((await session.undo())?.status).toBe("committed");
    expect(session.snapshot().workbook.document()).toEqual(documentBefore);
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  } finally {session.dispose();}
});

it("select-all cut moves Sheet1 catalogs to Sheet2 A1 with whole sheet selection and exact one-entry undo", async () => {
  const session = await fixture(), targetId = "sheet-2";
  try {
    expect((await session.execute({kind: "sheet.create", name: "Sheet2"})).status).toBe("committed");
    await session.selectHeader(id, {kind: "all"});
    expect(session.cutSelection()).toMatchObject({status: "cut", clipboard: {mode: "cut", axis: "sheet", range: area(0, 0, 99, 25)}});
    await session.selectCell(targetId, {row: 0, col: 0});
    const before = session.snapshot(), documentBefore = before.workbook.document();
    expect((await session.pasteClipboard()).status).toBe("committed");
    const after = session.snapshot(), documentAfter = after.workbook.document();
    expect(documentAfter.sheetOrder).toEqual([id, targetId]);
    expect(documentAfter.sheets[id].columnFormats).toBeUndefined();
    expect(documentAfter.sheets[id].rowFormats).toBeUndefined();
    expect(documentAfter.sheets[id].cells).toHaveLength(0);
    expect(documentAfter.sheets[targetId].columnFormats).toEqual([{start: 2, end: 2, format: Y}]);
    expect(documentAfter.sheets[targetId].rowFormats).toEqual([{start: 3, end: 3, format: B}]);
    expect(documentAfter.sheets[targetId].cells).toHaveLength(1);
    expect(after.workbook.cell(targetId, {row: 1, col: 2})?.value).toBe("c2");
    expect(after.selection).toEqual({activeCell: {row: 0, col: 0}, ranges: [{...area(0, 0, 99, 25), whole: "sheet"}]});
    expect(after.activeSheetId).toBe(targetId);
    expect(after.clipboard).toBeNull();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect((await session.undo())?.status).toBe("committed");
    expect(session.snapshot().workbook.document()).toEqual(documentBefore);
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().activeSheetId).toBe(before.activeSheetId);
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  } finally {session.dispose();}
});

it("tiles column widths across E:G with one undo and exact redo", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 2, size: 215}, {index: 4, size: 99}]});
    await session.selectHeader(id, {kind: "column", index: 2}); expect(session.copySelection().status).toBe("copied");
    await session.selectHeader(id, {kind: "column", index: 4}); await session.selectHeader(id, {kind: "column", index: 6}, true);
    const before = session.snapshot().workbook.document(), depth = session.snapshot().history.undoDepth;
    expect((await session.execute({kind: "session.pasteClipboard"})).status).toBe("committed");
    expect(session.snapshot().workbook.document().sheets[id].columnWidths).toEqual({2: 215, 4: 215, 5: 215, 6: 215});
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});
it("cuts header C through the clipboard command to F1 and resolves hidden-result focus", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 2, size: 215}]});
    await session.selectHeader(id, {kind: "column", index: 2});
    await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 2, hidden: true}]});
    expect(session.goTo("C:C").ok).toBe(true);
    expect(session.cutSelection()).toMatchObject({status: "cut", clipboard: {axis: "columns"}});
    expect(session.goTo("F1")).toMatchObject({ok: true});
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 5});
    const before = session.snapshot().workbook.document(), depth = session.snapshot().history.undoDepth;
    expect((await session.execute({kind: "session.pasteClipboard"})).status).toBe("committed");
    const sheet = session.snapshot().workbook.document().sheets[id];
    expect(sheet.columnWidths).toEqual({5: 215}); expect(sheet.hiddenColumns).toEqual({5: true});
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 6});
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 6, 9, 6), whole: "columns"}]);
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});
it("copy header paste resolves active cell against the post-paste hidden map", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.selectHeader(id, {kind: "column", index: 2});
    await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 2, hidden: true}]});
    expect(session.goTo("C:C").ok).toBe(true);
    expect(session.copySelection()).toMatchObject({status: "copied", clipboard: {axis: "columns"}});
    expect(session.goTo("F1")).toMatchObject({ok: true});
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 5});
    const before = session.snapshot().workbook.document(), beforeSelection = session.snapshot().selection, depth = session.snapshot().history.undoDepth;
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(id).hiddenColumns).toEqual({2: true, 5: true});
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 6});
    expect(session.snapshot().selection.ranges).toEqual([{...area(0, 6, 9, 6), whole: "columns"}]);
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    const after = session.snapshot().workbook.document(), afterSelection = session.snapshot().selection;
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); expect(session.snapshot().selection).toEqual(beforeSelection);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after); expect(session.snapshot().selection).toEqual(afterSelection);
  } finally {session.dispose();}
});

it("unchanged self paste of a hidden column publishes visible selection without adding history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 2, hidden: true}]});
    await session.selectHeader(id, {kind: "column", index: 2});
    expect(session.copySelection()).toMatchObject({status: "copied", clipboard: {axis: "columns"}});
    const before = session.snapshot().workbook.document(), depth = session.snapshot().history.undoDepth;
    expect((await session.pasteClipboard()).status).toBe("unchanged");
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().history.undoDepth).toBe(depth);
    expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 3}, ranges: [{...area(0, 3, 9, 3), whole: "columns"}]});
  } finally {session.dispose();}
});

it("tiled hidden row paste recalculates SUBTOTAL and restores maps and results in one undo", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 2, col: 0, input: "x"}, {row: 7, col: 0, input: "y"}, {row: 8, col: 0, input: "z"},
      {row: 2, col: 2, input: "5"}, {row: 7, col: 2, input: "5"}, {row: 8, col: 2, input: "5"},
      {row: 0, col: 1, input: "=SUBTOTAL(109,C1:C10)"},
    ]});
    await session.selectHeader(id, {kind: "row", index: 2});
    await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 2, hidden: true}]});
    expect(session.goTo("3:3").ok).toBe(true);
    expect(session.copySelection().status).toBe("copied");
    session.goTo("8:9");
    const before = session.snapshot().workbook.document(), depth = session.snapshot().history.undoDepth;
    expect(session.snapshot().workbook.cell(id, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 10});
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(id).hiddenRows).toEqual({2: true, 7: true, 8: true});
    expect(session.snapshot().workbook.cell(id, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 0});
    expect(session.snapshot().selection.activeCell).toEqual({row: 9, col: 0});
    expect(session.snapshot().selection.ranges).toEqual([{...area(9, 0, 9, 9), whole: "rows"}]);
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});

it("axis paste resolves visibility after merge anchoring and restores exact selection history", async () => {
  const session = createWorkbookSession({rows: 3, cols: 10}, () => {});
  try {
    await session.execute({kind: "cells.merge", sheetId: id, range: area(0, 6, 0, 7), mode: "all", coveredContent: "reject"});
    await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 2, hidden: true}, {index: 6, hidden: true}]});
    expect(session.goTo("C:C").ok).toBe(true);
    expect(session.copySelection().status).toBe("copied");
    expect(session.goTo("F1").ok).toBe(true);
    const before = session.snapshot().workbook.document(), beforeSelection = session.snapshot().selection, depth = session.snapshot().history.undoDepth;
    expect(beforeSelection).toEqual({activeCell: {row: 0, col: 5}, ranges: [area(0, 5)]});
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(id).hiddenColumns).toEqual({2: true, 5: true, 6: true});
    expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 7}, ranges: [{...area(0, 6, 2, 7), whole: "columns"}]});
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    const after = session.snapshot().workbook.document(), afterSelection = session.snapshot().selection;
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().selection).toEqual(beforeSelection);
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(after);
    expect(session.snapshot().selection).toEqual(afterSelection);
  } finally {session.dispose();}
});

it("outline-only hidden destination advances focus and whole-row selection with exact history", async () => {
  const session = createWorkbookSession({rows: 40, cols: 8}, () => {});
  try {
    expect((await session.execute({kind: "outline.create", sheetId: id, axis: "row", start: 2, end: 3, collapsed: true})).status).toBe("committed");
    // Header rows 3:4 include the collapsed lanes themselves.
    await session.selectHeader(id, {kind: "row", index: 2});
    await session.selectHeader(id, {kind: "row", index: 3}, true);
    expect(session.copySelection()).toMatchObject({status: "copied", clipboard: {axis: "rows", range: area(2, 0, 3, 7), rows: 2, cols: 8}});
    await session.selectHeader(id, {kind: "row", index: 9});
    const before = session.snapshot().workbook.document(), beforeSelection = session.snapshot().selection;
    const depth = session.snapshot().history.undoDepth;
    expect(beforeSelection).toEqual({activeCell: {row: 9, col: 0}, ranges: [{...area(9, 0, 9, 7), whole: "rows"}]});
    expect((await session.pasteClipboard()).status).toBe("committed");
    const sheet = session.snapshot().workbook.document().sheets[id];
    expect(sheet.rowGroups).toEqual([
      {id: "outline-1", start: 2, end: 3, collapsed: true},
      {id: "outline-2", start: 9, end: 10, collapsed: true},
    ]);
    expect(sheet.columnGroups ?? []).toEqual([]);
    expect(sheet.hiddenRows ?? {}).toEqual({}); expect(sheet.hiddenColumns ?? {}).toEqual({});
    // resolveWorkbookHeaderActiveCell searches forward past collapsed 9:10.
    // Row 11 is outside the footprint, so completion selects that whole row.
    expect(session.snapshot().selection).toEqual({activeCell: {row: 11, col: 0}, ranges: [{...area(11, 0, 11, 7), whole: "rows"}]});
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    const after = session.snapshot().workbook.document(), afterSelection = session.snapshot().selection;
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().selection).toEqual(beforeSelection);
    expect(session.snapshot().history.undoDepth).toBe(depth);
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(after);
    expect(session.snapshot().selection).toEqual(afterSelection);
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
  } finally {session.dispose();}
});

it.each(["single", "tiles", "expanded tiles"] as const)("G18 outline header %s paste has exact history and a visible active cell", async kind => {
  const session = createWorkbookSession({rows: 40, cols: 8}, () => {});
  try {
    const expanded = kind === "expanded tiles";
    expect((await session.execute({kind: "outline.create", sheetId: id, axis: "row", start: expanded ? 1 : 2,
      end: expanded ? 4 : 3, collapsed: !expanded})).status).toBe("committed");
    await session.selectHeader(id, {kind: "row", index: 1});
    await session.selectHeader(id, {kind: "row", index: 4}, true);
    expect(session.copySelection().status).toBe("copied");
    await session.selectHeader(id, {kind: "row", index: 9});
    if (kind !== "single") await session.selectHeader(id, {kind: "row", index: 16}, true);
    const before = session.snapshot().workbook.document(), depth = session.snapshot().history.undoDepth;
    expect((await session.pasteClipboard()).status).toBe("committed");
    const sheet = session.snapshot().workbook.document().sheets[id];
    // Excel rows 11:12 and 15:16, or expanded rows 10:17.
    expect(sheet.rowGroups).toEqual(expanded ? [
      {id: "outline-1", start: 1, end: 4, collapsed: false}, {id: "outline-3", start: 9, end: 16, collapsed: false},
    ] : [
      {id: "outline-1", start: 2, end: 3, collapsed: true}, {id: "outline-2", start: 10, end: 11, collapsed: true},
      ...(kind === "tiles" ? [{id: "outline-3", start: 14, end: 15, collapsed: true}] : []),
    ]);
    expect(sheet.columnGroups ?? []).toEqual([]); expect(sheet.hiddenRows ?? {}).toEqual({}); expect(sheet.hiddenColumns ?? {}).toEqual({});
    const hidden = session.snapshot().workbook.sheet(id).rowGroups.filter(group => group.collapsed)
      .flatMap(group => Array.from({length: group.end - group.start + 1}, (_, offset) => group.start + offset));
    expect(hidden).toEqual(expanded ? [] : kind === "tiles" ? [2, 3, 10, 11, 14, 15] : [2, 3, 10, 11]);
    expect(session.snapshot().selection.activeCell).toEqual({row: 9, col: 0});
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});
