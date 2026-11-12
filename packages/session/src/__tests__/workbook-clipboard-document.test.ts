import {expect, it} from "vitest";
import {prepareWorkbookClipboardDocuments} from "../workbook-clipboard-document";
import {createWorkbookSession} from "../workbook-session";
const sheetId = "sheet-1";
async function fixture() {
  const source = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await source.pasteText("=B1+1\t3\nsecret\tsecret\n=B3+2\t5");
  source.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, {start: {row: 2, col: 0}, end: {row: 2, col: 1}},
  ]});
  expect(source.copySelection().status).toBe("copied");
  return {source, documents: JSON.parse(JSON.stringify(source.exportClipboardDocuments()))};
}
it("pastes portable multi-area formulas atomically and preserves gaps and exact undo", async () => {
  const {source, documents} = await fixture(), target = createWorkbookSession({rows: 20, cols: 10}, () => {});
  expect(JSON.stringify(documents)).not.toContain("secret");
  await target.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 2, input: "gap"}]});
  target.selectCell(sheetId, {row: 4, col: 2}); const before = target.snapshot();
  expect((await target.pasteClipboardDocuments(documents)).status).toBe("committed");
  expect(target.snapshot().workbook.cell(sheetId, {row: 4, col: 2})?.input).toBe("=D5+1");
  expect(target.snapshot().workbook.cell(sheetId, {row: 6, col: 2})?.input).toBe("=D7+2");
  expect(target.snapshot().workbook.cell(sheetId, {row: 5, col: 2})?.input).toBe("gap");
  expect(target.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  expect(target.snapshot().selection.ranges).toEqual([
    {start: {row: 4, col: 2}, end: {row: 4, col: 3}}, {start: {row: 6, col: 2}, end: {row: 6, col: 3}},
  ]);
  await target.undo(); expect(target.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(source.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("=B1+1");
  source.dispose(); target.dispose();
});
it("rejects malformed regions and rolls back every area when a later destination rejects", async () => {
  const {source, documents} = await fixture(), target = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const initial = target.snapshot();
  expect((await target.pasteClipboardDocuments([...documents, documents[0]])).status).toBe("rejected");
  const invalid = structuredClone(documents); invalid[1].sheet.name = "Different";
  expect((await target.pasteClipboardDocuments(invalid)).status).toBe("rejected");
  expect(target.snapshot()).toBe(initial);
  await target.execute({kind: "cells.merge", sheetId, range: {start: {row: 2, col: 0}, end: {row: 2, col: 1}}, mode: "all", coveredContent: "reject"});
  const before = target.snapshot(); expect((await target.pasteClipboardDocuments(documents)).status).toBe("rejected");
  expect(target.snapshot()).toBe(before);
  source.dispose(); target.dispose();
});
it("exports a cut as portable copy content without move authority", async () => {
  const source = createWorkbookSession({}, () => {}), target = createWorkbookSession({}, () => {});
  await source.pasteText("retained"); source.cutSelection();
  expect((await target.pasteClipboardDocuments(JSON.parse(JSON.stringify(source.exportClipboardDocuments())))).status).toBe("committed");
  expect(source.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("retained");
  expect(source.snapshot().clipboard?.mode).toBe("cut");
  source.dispose(); target.dispose();
});
it("keeps shared statistical rules as one population across copied areas", async () => {
  for (const portable of [false, true]) {
    const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
    await session.pasteText("1\n100\n9");
    await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
      condition: {type: "averageValues", operator: "aboveAverage"}, format: {bold: true},
    }});
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [
      {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 2, col: 0}, end: {row: 2, col: 0}},
    ]});
    session.copySelection(); const documents = JSON.parse(JSON.stringify(session.exportClipboardDocuments()));
    session.selectCell(sheetId, {row: 4, col: 2}); const before = session.snapshot();
    expect((await (portable ? session.pasteClipboardDocuments(documents) : session.pasteClipboard())).status).toBe("committed");
    const workbook = session.snapshot().workbook, copied = workbook.document().sheets[sheetId].conditionalFormats!;
    expect(copied).toHaveLength(2);
    expect(copied[1].ranges).toEqual([{start: {row: 4, col: 2}, end: {row: 4, col: 2}}, {start: {row: 6, col: 2}, end: {row: 6, col: 2}}]);
    expect(workbook.format(sheetId, {row: 4, col: 2}).format?.bold).not.toBe(true);
    expect(workbook.format(sheetId, {row: 6, col: 2}).format?.bold).toBe(true);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    session.dispose();
  }
});

it("rejects portable outline axis mismatches with invalidClipboardDocument without publishing", async () => {
  const session = createWorkbookSession({rows: 16, cols: 8}, () => {});
  try {
    const document = {range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}},
      sheet: {id: sheetId, name: "Sheet1", gridRows: 16, gridCols: 8, cells: [], borderEdges: {}},
      axisOutlines: {rows: [{start: 0, end: 1, collapsed: false}]}};
    const before = session.snapshot();
    expect(prepareWorkbookClipboardDocuments([document])).toMatchObject({status: "rejected", code: "invalidClipboardDocument"});
    expect(await session.pasteClipboardDocuments([document])).toMatchObject({status: "rejected", code: "invalidClipboardDocument"});
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});
it.each([
  ["populated", [{start: 2, end: 3, collapsed: false}]],
  ["empty", []],
])("rejects a %s columns outline family on a rows document with invalidClipboardDocument without publishing", async (_population, columns) => {
  const session = createWorkbookSession({rows: 16, cols: 16}, () => {});
  try {
    const document = {axis: "rows", range: {start: {row: 1, col: 0}, end: {row: 10, col: 15}},
      sheet: {id: sheetId, name: "Sheet1", gridRows: 16, gridCols: 16, cells: [], borderEdges: {}},
      axisOutlines: {columns}};
    const before = session.snapshot();
    expect(prepareWorkbookClipboardDocuments([document])).toEqual({status: "rejected", code: "invalidClipboardDocument",
      message: "Range document outlines require matching axis intent."});
    expect(await session.pasteClipboardDocuments([document])).toMatchObject({status: "rejected", code: "invalidClipboardDocument"});
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});
it("rejects oversized portable outline families with clipboardLimit without publishing", async () => {
  const session = createWorkbookSession({rows: 16, cols: 8}, () => {});
  try {
    const group = {start: 0, end: 0, collapsed: false};
    const document = {axis: "rows", range: {start: {row: 0, col: 0}, end: {row: 1, col: 7}},
      sheet: {id: sheetId, name: "Sheet1", gridRows: 16, gridCols: 8, cells: [], borderEdges: {}},
      axisOutlines: {rows: Array.from({length: 1_000_000}, () => group)}};
    const before = session.snapshot();
    expect(prepareWorkbookClipboardDocuments([document])).toMatchObject({status: "rejected", code: "clipboardLimit", message: "Calculation limit exceeded: maxMaterializedCells"});
    expect(await session.pasteClipboardDocuments([document])).toMatchObject({status: "rejected", code: "clipboardLimit", message: "Calculation limit exceeded: maxMaterializedCells"});
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});
it("pastes portable nested row outlines into an independent session with exact undo and redo", async () => {
  const source = createWorkbookSession({rows: 16, cols: 8}, () => {}), target = createWorkbookSession({rows: 16, cols: 8}, () => {});
  try {
    for (const [start, end, collapsed] of [[2, 9, false], [4, 6, true]] as const)
      expect((await source.execute({kind: "outline.create", sheetId, axis: "row", start, end, collapsed})).status).toBe("committed");
    expect((await source.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 5, hidden: true}, {index: 10, hidden: true}]})).status).toBe("committed");
    expect(source.goTo("2:11").ok).toBe(true); expect(source.copySelection().status).toBe("copied");
    const documents = JSON.parse(JSON.stringify(source.exportClipboardDocuments()));
    expect(documents).toHaveLength(1);
    expect(documents[0].axisOutlines).toEqual({rows: [{start: 2, end: 9, collapsed: false}, {start: 4, end: 6, collapsed: true}]});
    target.selectCell(sheetId, {row: 3, col: 0}); const before = target.snapshot();
    expect((await target.pasteClipboardDocuments(documents)).status).toBe("committed");
    const after = target.snapshot();
    expect(after.workbook.document().sheets[sheetId].rowGroups).toEqual([
      {id: "outline-1", start: 4, end: 11, collapsed: false}, {id: "outline-2", start: 6, end: 8, collapsed: true},
    ]);
    expect(after.workbook.document().sheets[sheetId].hiddenRows).toEqual({7: true, 12: true});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await target.undo(); expect(target.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(target.snapshot().selection).toEqual(before.selection);
    await target.redo(); expect(target.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(target.snapshot().selection).toEqual(after.selection);
    const second = {...documents[0], range: {start: {row: 11, col: 0}, end: {row: 12, col: 7}}, axisOutlines: {rows: []},
      sheet: {...documents[0].sheet, hiddenRows: {}}};
    const unchanged = target.snapshot();
    expect(await target.pasteClipboardDocuments([documents[0], second])).toMatchObject({status: "rejected", code: "invalidRangePaste"});
    expect(target.snapshot()).toBe(unchanged);
  } finally {source.dispose(); target.dispose();}
});
