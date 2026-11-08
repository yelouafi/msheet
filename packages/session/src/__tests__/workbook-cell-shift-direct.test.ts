import type {SelectionState} from "@msheet/core/types";
import {describe, expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession, type WorkbookSession} from "../workbook-session";
import {getWorkbookCellShiftDialogReadModel} from "../workbook-cell-shift-dialog";
import {getWorkbookContextMenuReadModel} from "../workbook-context-menu";
import {getWholeAxisSelection} from "../workbook-selection-axes";
import {getWorkbookCommandCatalogReadModel} from "../workbook-command-catalog";

// Excel reference: Excel 16.114 for Mac, probed 2026-10-22 on A1:C6 holding r*10+c. Entire-row and entire-column
// ranges insert or delete without a shift choice; rows 2 and 5 selected apart insert a blank row before each and
// delete both; columns A and C selected apart delete to leave only B (now in A).
const id = "sheet-1";
const grid = "11\t12\t13\n21\t22\t23\n31\t32\t33\n41\t42\t43\n51\t52\t53\n61\t62\t63";
const rows = (...indexes: number[]) => ({activeCell: {row: indexes[0], col: 0},
  ranges: indexes.map(row => ({start: {row, col: 0}, end: {row, col: 2}}))});
const columnA = (session: WorkbookSession) => Array.from({length: 8}, (_, row) => session.snapshot().workbook.cell(id, {row, col: 0})?.input ?? "");
const rowValues = (session: WorkbookSession, row: number) => [0, 1, 2].map(col => session.snapshot().workbook.cell(id, {row, col})?.input ?? "");

// Set intent through the same header gestures as the app, then retain the oracle's active cell.
async function selectHeaders(session: WorkbookSession, sheetId: string, selection: SelectionState, axis: "row" | "column") {
  const key = axis === "row" ? "row" : "col";
  for (const [index, range] of selection.ranges.entries()) {
    await session.selectHeader(sheetId, {kind: axis, index: range.start[key]}, false, index > 0);
    if (range.end[key] !== range.start[key]) await session.selectHeader(sheetId, {kind: axis, index: range.end[key]}, true);
  }
  session.select(sheetId, {...session.snapshot().selection, activeCell: selection.activeCell});
}

async function probeSession() {
  const session = createWorkbookSession({rows: 8, cols: 3}, () => {});
  await session.pasteText(grid);
  session.clearHistory();
  return session;
}

it("detects whole rows, whole columns and the whole sheet across every selected area", () => {
  const area = (top: number, left: number, bottom: number, right: number) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});
  expect(getWholeAxisSelection([{...area(1, 0, 2, 2), whole: "rows"}])).toEqual({rows: true, columns: false});
  expect(getWholeAxisSelection([{...area(2, 2, 1, 0), whole: "rows"}])).toEqual({rows: true, columns: false});
  expect(getWholeAxisSelection([{...area(0, 1, 7, 1), whole: "columns"}])).toEqual({rows: false, columns: true});
  expect(getWholeAxisSelection([{...area(0, 0, 7, 2), whole: "sheet"}])).toEqual({rows: true, columns: true});
  expect(getWholeAxisSelection([{...area(1, 0, 1, 2), whole: "rows"}, {...area(4, 0, 4, 2), whole: "rows"}])).toEqual({rows: true, columns: false});
  expect(getWholeAxisSelection([area(1, 0, 1, 2), area(4, 0, 4, 1)])).toEqual({rows: false, columns: false});
  expect(getWholeAxisSelection([area(0, 0, 6, 0)])).toEqual({rows: false, columns: false});
  expect(getWholeAxisSelection([area(1, 1, 1, 2)])).toEqual({rows: false, columns: false});
  expect(getWholeAxisSelection([])).toEqual({rows: false, columns: false});
});

it("answers direct with the entire-row or entire-column option for whole rows or columns, else choose", async () => {
  const session = await probeSession();
  try {
    const answer = (mode: "insert" | "delete") => getWorkbookCellShiftDialogReadModel(session.snapshot(), mode).answer;
    await selectHeaders(session, id, {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 2}}]}, "row");
    expect(answer("insert")).toEqual({kind: "direct", option: {id: "entireRow", enabled: true,
      command: {kind: "session.spliceSelection", axis: "row", operation: "insertBefore"}}});
    expect(answer("delete")).toEqual({kind: "direct", option: {id: "entireRow", enabled: true,
      command: {kind: "session.spliceSelection", axis: "row", operation: "delete"}}});
    await selectHeaders(session, id, {activeCell: {row: 0, col: 1}, ranges: [{start: {row: 0, col: 1}, end: {row: 7, col: 2}}]}, "column");
    expect(answer("insert")).toEqual({kind: "direct", option: {id: "entireColumn", enabled: true,
      command: {kind: "session.spliceSelection", axis: "column", operation: "insertBefore"}}});
    await selectHeaders(session, id, rows(1, 4), "row");
    expect(answer("delete")).toEqual({kind: "direct", option: {id: "entireRow", enabled: true,
      command: {kind: "session.spliceSelection", axis: "row", operation: "delete"}}});
    // A partial range, a disjoint partial selection and the whole sheet still ask.
    for (const selection of [
      {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 1}}]},
      {activeCell: {row: 4, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 1}}, {start: {row: 4, col: 0}, end: {row: 4, col: 1}}]},
      {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 7, col: 2}}]},
    ]) {
      session.select(id, selection);
      for (const mode of ["insert", "delete"] as const) {
        const model = getWorkbookCellShiftDialogReadModel(session.snapshot(), mode);
        expect(model.answer).toEqual({kind: "choose"});
        expect(model.options).toHaveLength(4);
      }
    }
  } finally {session.dispose();}
});

it("runs the direct whole-row command as one undo entry, same as choosing Entire row in the dialog", async () => {
  const session = await probeSession();
  try {
    const before = session.snapshot().workbook.document();
    await selectHeaders(session, id, {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 2}}]}, "row");
    const model = getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert");
    expect(model.answer.kind).toBe("direct");
    if (model.answer.kind !== "direct") return;
    expect(model.answer.option).toBe(model.options.find(option => option.id === "entireRow"));
    expect((await session.execute(model.answer.option.command)).status).toBe("committed");
    expect(columnA(session)).toEqual(["11", "", "", "21", "31", "41", "51", "61"]);
    expect(session.snapshot().history.undoDepth).toBe(1);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before);
  } finally {session.dispose();}
});

it("inserts a row before each of several whole rows selected apart, in one undo entry", async () => {
  const session = await probeSession();
  try {
    const before = session.snapshot().workbook.document();
    await selectHeaders(session, id, rows(1, 4), "row");
    const model = getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert");
    if (model.answer.kind !== "direct") throw new Error("expected a direct answer");
    expect((await session.execute(model.answer.option.command)).status).toBe("committed");
    expect(columnA(session)).toEqual(["11", "", "21", "31", "41", "", "51", "61"]);
    expect(rowValues(session, 6)).toEqual(["51", "52", "53"]);
    expect(session.snapshot().history.undoDepth).toBe(1);
    // The inserted bands are selected.
    expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 0},
      ranges: [{whole: "rows", start: {row: 1, col: 0}, end: {row: 1, col: 2}}, {whole: "rows", start: {row: 5, col: 0}, end: {row: 5, col: 2}}]});
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().history.undoDepth).toBe(0);
  } finally {session.dispose();}
});

it("deletes every whole row selected apart, in one undo entry", async () => {
  const session = await probeSession();
  try {
    const before = session.snapshot().workbook.document();
    await selectHeaders(session, id, {...rows(1, 4), activeCell: {row: 4, col: 1}}, "row");
    const model = getWorkbookCellShiftDialogReadModel(session.snapshot(), "delete");
    if (model.answer.kind !== "direct") throw new Error("expected a direct answer");
    expect((await session.execute(model.answer.option.command)).status).toBe("committed");
    expect(columnA(session)).toEqual(["11", "31", "41", "61", "", "", "", ""]);
    expect(session.snapshot().history.undoDepth).toBe(1);
    expect(session.snapshot().selection).toEqual({activeCell: {row: 3, col: 1},
      ranges: [{whole: "rows", start: {row: 1, col: 0}, end: {row: 1, col: 2}}, {whole: "rows", start: {row: 3, col: 0}, end: {row: 3, col: 2}}]});
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before);
  } finally {session.dispose();}
});

it("merges overlapping row areas and keeps adjacent areas separate", async () => {
  const session = await probeSession();
  try {
    // Rows 2:3 and 3:4 overlap: one band of three rows is deleted.
    await selectHeaders(session, id, {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 2}}, {start: {row: 2, col: 0}, end: {row: 3, col: 2}}]}, "row");
    const remove = getWorkbookCellShiftDialogReadModel(session.snapshot(), "delete");
    if (remove.answer.kind !== "direct") throw new Error("expected a direct answer");
    expect((await session.execute(remove.answer.option.command)).status).toBe("committed");
    expect(columnA(session)).toEqual(["11", "51", "61", "", "", "", "", ""]);
    expect(session.snapshot().selection.ranges).toEqual([{whole: "rows", start: {row: 1, col: 0}, end: {row: 3, col: 2}}]);
    await session.undo();
    // Rows 2 and 3 as separate areas delete both; the rows that close up form one selected band.
    await selectHeaders(session, id, rows(1, 2), "row");
    const removeAdjacent = getWorkbookCellShiftDialogReadModel(session.snapshot(), "delete");
    if (removeAdjacent.answer.kind !== "direct") throw new Error("expected a direct answer");
    expect((await session.execute(removeAdjacent.answer.option.command)).status).toBe("committed");
    expect(columnA(session)).toEqual(["11", "41", "51", "61", "", "", "", ""]);
    expect(session.snapshot().selection.ranges).toEqual([{whole: "rows", start: {row: 1, col: 0}, end: {row: 1, col: 2}}]);
    await session.undo();
    // Rows 2 and 3 as separate areas insert one row before each.
    await selectHeaders(session, id, rows(1, 2), "row");
    const insert = getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert");
    if (insert.answer.kind !== "direct") throw new Error("expected a direct answer");
    expect((await session.execute(insert.answer.option.command)).status).toBe("committed");
    expect(columnA(session)).toEqual(["11", "", "21", "", "31", "41", "51", "61"]);
  } finally {session.dispose();}
});

it("deletes whole columns selected apart", async () => {
  const session = await probeSession();
  try {
    await selectHeaders(session, id, {activeCell: {row: 0, col: 2}, ranges: [{start: {row: 0, col: 0}, end: {row: 7, col: 0}}, {start: {row: 0, col: 2}, end: {row: 7, col: 2}}]}, "column");
    const model = getWorkbookCellShiftDialogReadModel(session.snapshot(), "delete");
    if (model.answer.kind !== "direct") throw new Error("expected a direct answer");
    expect(model.answer.option.id).toBe("entireColumn");
    expect((await session.execute(model.answer.option.command)).status).toBe("committed");
    expect(rowValues(session, 0)).toEqual(["12", "", ""]);
    expect(rowValues(session, 5)).toEqual(["62", "", ""]);
    expect(session.snapshot().history.undoDepth).toBe(1);
  } finally {session.dispose();}
});

it("disables the direct option on a protected sheet as the menu shows, and execution rejects it", async () => {
  const session = await probeSession();
  try {
    await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, insertRows: true}}});
    await selectHeaders(session, id, rows(1, 4), "row");
    const insert = getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert");
    const remove = getWorkbookCellShiftDialogReadModel(session.snapshot(), "delete");
    expect(insert).toMatchObject({enabled: true, answer: {kind: "direct", option: {id: "entireRow", enabled: true}}});
    expect(remove).toMatchObject({enabled: false, answer: {kind: "direct", option: {id: "entireRow", enabled: false}}});
    if (remove.answer.kind !== "direct") return;
    const before = session.snapshot().workbook.document(), history = session.snapshot().history;
    expect((await session.execute(remove.answer.option.command)).status).toBe("rejected");
    expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().history).toEqual(history);
  } finally {session.dispose();}
});

it("keeps the menu disabled with the direct option even when another dialog option is allowed", async () => {
  const session = await probeSession();
  try {
    await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, deleteColumns: true}}});
    await selectHeaders(session, id, rows(1, 4), "row");
    const model = getWorkbookCellShiftDialogReadModel(session.snapshot(), "delete");
    expect(model.options.find(option => option.id === "entireColumn")?.enabled).toBe(true);
    expect(model).toMatchObject({enabled: false, answer: {kind: "direct", option: {id: "entireRow", enabled: false}}});
  } finally {session.dispose();}
});

it("keeps Insert rows below on the active row for rows selected apart", async () => {
  const session = await probeSession();
  try {
    await selectHeaders(session, id, {...rows(1, 4), activeCell: {row: 4, col: 0}}, "row");
    expect((await session.execute({kind: "session.spliceSelection", axis: "row", operation: "insertAfter"})).status).toBe("committed");
    expect(columnA(session)).toEqual(["11", "21", "31", "41", "51", "", "61", ""]);
  } finally {session.dispose();}
});

it("matches the row header context menu's insert and delete items", async () => {
  const session = await probeSession();
  try {
    await selectHeaders(session, id, rows(1, 4), "row");
    const menu = getWorkbookContextMenuReadModel(session.snapshot(), "row");
    const items = menu.sections.find(section => section.id === "structure")!.items;
    for (const [mode, itemId] of [["insert", "row.insertBefore"], ["delete", "row.delete"]] as const) {
      const answer = getWorkbookCellShiftDialogReadModel(session.snapshot(), mode).answer;
      if (answer.kind !== "direct") throw new Error("expected a direct answer");
      const item = items.find(item => item.id === itemId)!;
      expect(item.command).toEqual(answer.option.command);
      expect(item.enabled).toBe(answer.option.enabled);
    }
  } finally {session.dispose();}
});

it("disables the direct option when any selected row area holds a generated PivotTable", async () => {
  const session = createWorkbookSession({rows: 30, cols: 6}, () => {});
  try {
    await session.pasteText("Region\tSales\nEast\t20\nWest\t30");
    expect((await session.execute({kind: "pivot.createOnNewSheet", name: "Report", sheetName: "Report",
      source: {kind: "range", sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    const report = session.snapshot().workbook.pivotReports()[0], sheet = session.snapshot().workbook.sheet(report.sheetId);
    const top = Math.min(report.range!.start.row, report.range!.end.row), bottom = Math.max(report.range!.start.row, report.range!.end.row);
    const wholeRow = (row: number) => ({start: {row, col: 0}, end: {row, col: sheet.columns - 1}});
    // The active cell lies outside the report; another area covers its first row.
    await selectHeaders(session, report.sheetId, {activeCell: {row: bottom + 10, col: 0}, ranges: [wholeRow(top), wholeRow(bottom + 10)]}, "row");
    for (const mode of ["insert", "delete"] as const)
      expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), mode)).toMatchObject({enabled: false, answer: {kind: "direct", option: {enabled: false}}});
    await selectHeaders(session, report.sheetId, {activeCell: {row: bottom + 10, col: 0}, ranges: [wholeRow(bottom + 5), wholeRow(bottom + 10)]}, "row");
    for (const mode of ["insert", "delete"] as const)
      expect(getWorkbookCellShiftDialogReadModel(session.snapshot(), mode)).toMatchObject({enabled: true, answer: {kind: "direct", option: {enabled: true}}});
  } finally {session.dispose();}
});

it("gives the dialog, the row context menu and the catalog one availability for rows apart around a PivotTable", async () => {
  const session = createWorkbookSession({rows: 30, cols: 6}, () => {});
  try {
    await session.pasteText("Region\tSales\nEast\t20\nWest\t30");
    expect((await session.execute({kind: "pivot.createOnNewSheet", name: "Report", sheetName: "Report",
      source: {kind: "range", sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    const report = session.snapshot().workbook.pivotReports()[0], sheet = session.snapshot().workbook.sheet(report.sheetId);
    const top = Math.min(report.range!.start.row, report.range!.end.row), bottom = Math.max(report.range!.start.row, report.range!.end.row);
    const wholeRow = (row: number) => ({start: {row, col: 0}, end: {row, col: sheet.columns - 1}});
    const availability = () => {
      const snapshot = session.snapshot(), structure = getWorkbookContextMenuReadModel(snapshot, "row").sections.find(section => section.id === "structure")!.items;
      const catalog = getWorkbookCommandCatalogReadModel(snapshot).items;
      return {
        dialogInsert: getWorkbookCellShiftDialogReadModel(snapshot, "insert").enabled, dialogDelete: getWorkbookCellShiftDialogReadModel(snapshot, "delete").enabled,
        contextInsert: structure.find(item => item.id === "row.insertBefore")!.enabled, contextDelete: structure.find(item => item.id === "row.delete")!.enabled,
        catalogInsert: catalog.find(item => item.id === "insert-rows-above")!.enabled, catalogDelete: catalog.find(item => item.id === "delete-rows")!.enabled,
      };
    };
    // The report's first row and a row below it, with the active cell outside the report.
    await selectHeaders(session, report.sheetId, {activeCell: {row: bottom + 5, col: 0}, ranges: [wholeRow(top), wholeRow(bottom + 5)]}, "row");
    expect(availability()).toEqual({dialogInsert: false, dialogDelete: false, contextInsert: false, contextDelete: false, catalogInsert: false, catalogDelete: false});
    await selectHeaders(session, report.sheetId, {activeCell: {row: bottom + 5, col: 0}, ranges: [wholeRow(bottom + 2), wholeRow(bottom + 5)]}, "row");
    expect(availability()).toEqual({dialogInsert: true, dialogDelete: true, contextInsert: true, contextDelete: true, catalogInsert: true, catalogDelete: true});
  } finally {session.dispose();}
});

describe("whole columns selected apart", () => {
  const letters = async () => {
    const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
    await session.pasteText("a\tb\tc\td\te");
    session.clearHistory();
    return session;
  };
  const rowOne = (session: WorkbookSession) => Array.from({length: 8}, (_, col) => session.snapshot().workbook.cell(id, {row: 0, col})?.input ?? "");
  const column = (col: number) => ({whole: "columns" as const, start: {row: 0, col}, end: {row: 7, col}});

  it("inserts a column before each area in one undo entry and selects the inserted columns", async () => {
    const session = await letters();
    try {
      const before = session.snapshot();
      await selectHeaders(session, id, {activeCell: {row: 0, col: 2}, ranges: [column(0), column(2)]}, "column");
      const selected = session.snapshot().selection;
      const model = getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert");
      if (model.answer.kind !== "direct") throw new Error("expected a direct answer");
      expect(model.answer.option.id).toBe("entireColumn");
      expect((await session.execute(model.answer.option.command)).status).toBe("committed");
      expect(rowOne(session)).toEqual(["", "a", "b", "", "c", "d", "e", ""]);
      const after = session.snapshot();
      expect(after.selection).toEqual({activeCell: {row: 0, col: 3}, ranges: [column(0), column(3)]});
      expect(after.history.undoDepth).toBe(1);
      await session.undo();
      expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(session.snapshot().selection).toEqual(selected);
      expect(session.snapshot().history.undoDepth).toBe(0);
      await session.redo();
      expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
      expect(session.snapshot().selection).toEqual(after.selection);
    } finally {session.dispose();}
  });

  it("deletes every area and selects the columns that moved in, restoring the selection on undo and redo", async () => {
    const session = await letters();
    try {
      const before = session.snapshot();
      await selectHeaders(session, id, {activeCell: {row: 0, col: 2}, ranges: [column(0), column(2)]}, "column");
      const selected = session.snapshot().selection;
      const model = getWorkbookCellShiftDialogReadModel(session.snapshot(), "delete");
      if (model.answer.kind !== "direct") throw new Error("expected a direct answer");
      expect((await session.execute(model.answer.option.command)).status).toBe("committed");
      expect(rowOne(session)).toEqual(["b", "d", "e", "", "", "", "", ""]);
      const after = session.snapshot();
      expect(after.selection).toEqual({activeCell: {row: 0, col: 1}, ranges: [column(0), column(1)]});
      expect(after.history.undoDepth).toBe(1);
      await session.undo();
      expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(session.snapshot().selection).toEqual(selected);
      await session.redo();
      expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
      expect(session.snapshot().selection).toEqual(after.selection);
    } finally {session.dispose();}
  });
});

it("pastes a copied cell once into whole rows or whole columns instead of tiling them", async () => {
  const session = createWorkbookSession({rows: 8, cols: 3}, () => {});
  try {
    await session.pasteText("Fill");
    expect(session.copySelection()).toMatchObject({status: "copied"});
    await selectHeaders(session, id, {activeCell: {row: 0, col: 1}, ranges: [{start: {row: 0, col: 1}, end: {row: 7, col: 1}}]}, "column");
    expect(await session.pasteClipboard()).toMatchObject({status: "committed"});
    expect(Array.from({length: 8}, (_, row) => session.snapshot().workbook.cell(id, {row, col: 1})?.input ?? "")).toEqual(["Fill", "", "", "", "", "", "", ""]);
    await selectHeaders(session, id, {activeCell: {row: 2, col: 0}, ranges: [{start: {row: 2, col: 0}, end: {row: 3, col: 2}}]}, "row");
    expect(await session.pasteClipboard()).toMatchObject({status: "committed"});
    expect([2, 3].map(row => rowValues(session, row))).toEqual([["Fill", "", ""], ["", "", ""]]);
  } finally {session.dispose();}
});
