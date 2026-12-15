import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookValidationControlReadModel} from "../workbook-validation-list";

const id = "sheet-1";
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const sourceRange = area(1, 0, 5, 2);
async function fixture(rows = 40) {
  const session = createWorkbookSession({rows, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  await session.pasteText("h\tb\tc\nx\t20\t=B2+1\ny\t30\t=B3+1\nx\t40\t=B4+1\ny\t50\t=B5+1\nx\t60\t=B6+1");
  expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: area(0, 0, 5, 2), criteria: {0: {type: "equals", value: "x"}}})).status).toBe("committed");
  session.goTo("A2:C6");
  return session;
}

it.each([false, true])("FC2 filtered paste publishes CF fill and DV input help (portable: %s)", async portable => {
  const session = await fixture();
  try {
    expect((await session.execute({kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [sourceRange], condition: {type: "formula", formula: "=$B2>30"}, format: {bgColor: "#ff0000"}}})).status).toBe("committed");
    expect((await session.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [area(1, 2, 5, 2)], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "customFormula", formula: "=C2>B2", formulaAnchor: {row: 1, col: 2}}, inputMessage: {title: "Check", message: "Greater than B"}}})).status).toBe("committed");
    expect((await session.execute({kind: "sheet.create", name: "Sheet2"})).status).toBe("committed");
    session.select(id, {activeCell: {row: 1, col: 0}, ranges: [sourceRange]});
    expect(session.copySelection()).toMatchObject({status: "copied", clipboard: {packed: true, rows: 3, cols: 3}});
    const documents = session.exportClipboardDocuments(); expect(documents).toHaveLength(1);
    expect(documents![0].sheet.conditionalFormats).toHaveLength(1); expect(documents![0].sheet.dataValidationRules).toHaveLength(1);
    session.selectCell("sheet-2", {row: 9, col: 0});
    const before = session.snapshot().workbook.document();
    expect((portable ? await session.pasteClipboardDocuments(JSON.parse(JSON.stringify(documents))) : await session.pasteClipboard()).status).toBe("committed");
    const after = session.snapshot();
    expect(after.selection.ranges).toEqual([area(9, 0, 11, 2)]);
    expect(after.workbook.formats("sheet-2", area(9, 0, 11, 2)).map(entry => entry.format?.bgColor)).toEqual([
      undefined, undefined, undefined, {hex: "#ff0000"}, {hex: "#ff0000"}, {hex: "#ff0000"}, {hex: "#ff0000"}, {hex: "#ff0000"}, {hex: "#ff0000"},
    ]);
    expect(after.workbook.sheet("sheet-2").conditionalFormats).toHaveLength(1);
    expect(after.workbook.sheet("sheet-2").dataValidationRules).toHaveLength(1);
    for (const row of [9, 10, 11]) {
      session.selectCell("sheet-2", {row, col: 2});
      expect(getWorkbookValidationControlReadModel(session.snapshot())).toMatchObject({kind: "inputHelp", cell: {row, col: 2}, inputMessage: {title: "Check", message: "Greater than B"}, options: []});
    }
    session.selectCell("sheet-2", {row: 12, col: 2});
    expect(getWorkbookValidationControlReadModel(session.snapshot())).toBeNull();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect((await session.execute({kind: "cells.edit", sheetId: "sheet-2", row: 10, col: 2, input: "0"})).status).toBe("rejected");
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});

it("FC2 binding budget exhaustion rejects as clipboardLimit and retains the clipboard and workbook", async () => {
  const session = await fixture();
  try {
    expect((await session.execute({kind: "cells.write", sheetId: id, writes: Array.from({length: 21}, (_, i) => ({row: i + 1, col: 0, input: i % 2 ? "y" : "x"}))})).status).toBe("committed");
    expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: area(0, 0, 21, 0), criteria: {0: {type: "equals", value: "x"}}})).status).toBe("committed");
    expect((await session.execute({kind: "conditionalFormat.create", sheetId: id,
      definition: {ranges: [area(1, 0, 21, 0)], condition: {type: "formula", formula: "=A2<>0"}, format: {bold: true}}})).status).toBe("committed");
    const loaded = loadWorkbookSession(session.snapshot().workbook.document(), {calculationLimits: {maxMaterializedCells: 200}}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    const limited = loaded.session;
    try {
      limited.goTo("J1"); expect(limited.copySelection().status).toBe("copied");
      limited.goTo("A2:A22");
      const before = limited.snapshot(), clipboard = limited.exportClipboardDocuments();
      expect(clipboard).toHaveLength(1);
      expect(before.workbook.sheet(id).conditionalFormats).toHaveLength(1);
      expect(limited.copySelection()).toEqual({status: "rejected", code: "clipboardLimit", message: "Calculation limit exceeded: maxMaterializedCells"});
      expect(limited.snapshot().clipboard).toBe(before.clipboard);
      expect(limited.exportClipboardDocuments()).toEqual(clipboard);
      expect(limited.snapshot().workbook).toBe(before.workbook);
      expect(limited.snapshot().history).toEqual(before.history);
    } finally {limited.dispose();}
  } finally {session.dispose();}
});

it("FA publishes source bounds and packed dimensions, visible TSV, finite paste selection and one undo entry", async () => {
  const session = await fixture();
  try {
    const copied = session.copySelection();
    expect(copied).toMatchObject({status: "copied", text: "x\t20\t21\nx\t40\t41\nx\t60\t61"});
    expect(session.snapshot().clipboard).toEqual({mode: "copy", sheetId: id, range: sourceRange, ranges: [sourceRange], rows: 3, cols: 3, packed: true});
    const documents = session.exportClipboardDocuments();
    expect(documents).toHaveLength(1);
    expect(documents![0].sheet.cells).toHaveLength(9);
    await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 10, hidden: true}]});
    session.goTo("E10");
    const before = session.snapshot();
    expect((await session.pasteClipboard()).status).toBe("committed");
    const after = session.snapshot();
    expect(after.selection).toEqual({activeCell: {row: 9, col: 4}, ranges: [area(9, 4, 11, 6)]});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(after.workbook.cells(id, area(9, 4, 11, 6)).map(({cell}) => cell.input)).toEqual(["x", "20", "21", "x", "40", "41", "x", "60", "61"]);
    expect(after.workbook.sheet(id).hiddenRows).toEqual({10: true});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    session.goTo("A20:C25");
    const depth = session.snapshot().history.undoDepth;
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().history.undoDepth).toBe(depth + 1);
    expect(session.snapshot().selection.ranges).toEqual([area(19, 0, 24, 2)]);
    expect(session.snapshot().workbook.cells(id, area(19, 0, 24, 2)).map(({cell}) => cell.input)).toEqual([
      "x", "20", "21", "x", "40", "41", "x", "60", "61", "x", "20", "21", "x", "40", "41", "x", "60", "61",
    ]);
    const target = createWorkbookSession({rows: 40, cols: 10}, error => {throw error;});
    try {
      target.goTo("E10");
      expect((await target.pasteClipboardDocuments(documents)).status).toBe("committed");
      expect(target.snapshot().selection.ranges).toEqual([area(9, 4, 11, 6)]);
      expect(target.snapshot().workbook.cells(id, area(9, 4, 11, 6)).map(({cell}) => cell.input)).toEqual(["x", "20", "21", "x", "40", "41", "x", "60", "61"]);
    } finally {target.dispose();}
  } finally {session.dispose();}
});

it("H2 filtered whole-column copy bounds TSV after packing and pastes a finite extent without widths", async () => {
  const session = await fixture(250003);
  try {
    await session.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 2, size: 215}]});
    expect((await session.execute({kind: "outline.create", sheetId: id, axis: "row", start: 6, end: 250002, collapsed: true})).status).toBe("committed");
    await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 5, col: 4, input: "below packed extent"}]});
    session.goTo("C:C");
    expect(session.copySelection()).toMatchObject({status: "copied", text: "c\n21\n41\n61", clipboard: {rows: 4, cols: 1, packed: true, range: area(0, 2, 250002, 2)}});
    expect(session.snapshot().clipboard?.axis).toBeUndefined();
    session.goTo("E1");
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().selection.ranges).toEqual([area(0, 4, 3, 4)]);
    expect(session.snapshot().workbook.cells(id, area(0, 4, 5, 4)).map(({cell}) => cell.input)).toEqual(["c", "21", "41", "61", "below packed extent"]);
    expect(session.snapshot().workbook.document().sheets[id].columnWidths).toEqual({2: 215});
  } finally {session.dispose();}
});

it("Alt+; then copy equals plain filtered copy; unrelated multi-area copies retain gaps and formulas", async () => {
  const session = await fixture();
  try {
    const plain = session.copySelection(), documents = session.exportClipboardDocuments();
    expect(session.selectVisibleCells()).toEqual({ok: true});
    expect(session.snapshot().selection.ranges).toHaveLength(3);
    expect(session.copySelection()).toEqual(plain);
    expect(session.exportClipboardDocuments()).toEqual(documents);
    session.select(id, {activeCell: {row: 1, col: 2}, ranges: [area(1, 2), area(5, 2)]});
    expect(session.copySelection()).toMatchObject({status: "copied", text: "21\n\"\"\n\"\"\n\"\"\n61", clipboard: {rows: 5, cols: 1}});
    expect(session.snapshot().clipboard?.packed).toBeUndefined();
    const areas = session.exportClipboardDocuments(); expect(areas).toHaveLength(2);
    expect(areas!.map(doc => doc.sheet.cells.map(cell => cell.data.content))).toEqual([
      [{kind: "formula", formula: "=B2+1"}], [{kind: "formula", formula: "=B6+1"}],
    ]);
  } finally {session.dispose();}
});

it("all-hidden filtered copy rejects without replacing the clipboard", async () => {
  const session = await fixture();
  try {
    session.copySelection(); const before = session.snapshot().clipboard;
    session.goTo("A3:C3");
    expect(session.copySelection()).toEqual({status: "rejected", code: "clipboardSelection", message: "No visible cells to copy."});
    expect(session.snapshot().clipboard).toBe(before);
  } finally {session.dispose();}
});

it("format painter retains all five filtered source rows", async () => {
  const session = await fixture();
  try {
    await session.formatSelection({bold: true});
    expect(session.captureFormatPainter().status).toBe("captured");
    session.goTo("E10");
    expect((await session.paintFormats()).status).toBe("committed");
    expect(session.snapshot().workbook.cells(id, area(9, 4, 14, 6)).map(({row, col, cell}) => [row, col, cell.format?.bold])).toEqual([
      [9, 4, true], [9, 5, true], [9, 6, true], [10, 4, true], [10, 5, true], [10, 6, true],
      [11, 4, true], [11, 5, true], [11, 6, true], [12, 4, true], [12, 5, true], [12, 6, true], [13, 4, true], [13, 5, true], [13, 6, true],
    ]);
  } finally {session.dispose();}
});

it("FD session cut includes hidden rows outside the filter and preserves cross-sheet filter rejection", async () => {
  const session = await fixture();
  try {
    await session.execute({kind: "sheet.create", name: "Sheet2"});
    session.goTo("A2:C6");
    expect(session.cutSelection()).toMatchObject({status: "cut", clipboard: {mode: "cut", rows: 5, cols: 3}, text: "x\t20\t21\ny\t30\t31\nx\t40\t41\ny\t50\t51\nx\t60\t61"});
    session.selectCell("sheet-2", {row: 9, col: 0});
    const before = session.snapshot();
    expect(await session.pasteClipboard()).toMatchObject({status: "rejected", message: "Worksheet filter moves require source and destination wholly inside the same filter body; headers, totals, boundary crossings and cross-sheet moves are unsupported."});
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
    await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 6, col: 0, input: "=1+2"}, {row: 7, col: 0, input: "=2+3"}, {row: 8, col: 0, input: "=3+4"}]});
    await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 7, hidden: true}]});
    session.select(id, {activeCell: {row: 6, col: 0}, ranges: [area(6, 0, 8, 0)]});
    expect(session.cutSelection()).toMatchObject({status: "cut", text: "3\n5\n7", clipboard: {rows: 3}});
    session.selectCell("sheet-2", {row: 9, col: 0});
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().workbook.cells("sheet-2", area(9, 0, 12, 0)).map(({cell}) => cell.input)).toEqual(["=1+2", "=2+3", "=3+4"]);
    expect(session.snapshot().workbook.cells(id, area(6, 0, 8, 0))).toHaveLength(0);
    expect(session.snapshot().workbook.sheet(id).hiddenRows).toEqual({7: true});
  } finally {session.dispose();}
});

it.each(["values", "formats", "column-width"] as const)("Paste Special %s uses only the packed extent", async mode => {
  const session = await fixture();
  try {
    await session.formatSelection({bold: true});
    await session.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 1, size: 215}]});
    session.goTo("E10:H14");
    await session.pasteText("keep\tkeep\tkeep\tkeep\nkeep\tkeep\tkeep\tkeep\nkeep\tkeep\tkeep\tkeep\nkeep\tkeep\tkeep\tkeep\nkeep\tkeep\tkeep\tkeep");
    session.goTo("A2:C6"); session.copySelection(); session.goTo("E10");
    expect((await session.pasteSpecial({mode, operation: "none", skipBlanks: false, transpose: false})).status).toBe("committed");
    expect(session.snapshot().selection.ranges).toEqual([area(9, 4, 11, 6)]);
    expect(session.snapshot().workbook.cells(id, area(12, 4, 13, 7)).map(({cell}) => cell.input)).toEqual(["keep", "keep", "keep", "keep", "keep", "keep", "keep", "keep"]);
    expect(session.snapshot().workbook.cell(id, {row: 9, col: 7})?.input).toBe("keep");
    if (mode === "values") expect(session.snapshot().workbook.cells(id, area(9, 4, 11, 6)).map(({cell}) => cell.input)).toEqual(["x", "20", "21", "x", "40", "41", "x", "60", "61"]);
    if (mode === "formats") expect(session.snapshot().workbook.cells(id, area(9, 4, 11, 6)).map(({cell}) => [cell.input, cell.format?.bold])).toEqual([["keep", true], ["keep", true], ["keep", true], ["keep", true], ["keep", true], ["keep", true], ["keep", true], ["keep", true], ["keep", true]]);
    if (mode === "column-width") expect(session.snapshot().workbook.document().sheets[id].columnWidths).toEqual({1: 215, 5: 215});
  } finally {session.dispose();}
});

it("Pivot Cut-to-Copy fallback never packs filtered or manually hidden rows", async () => {
  const session = await fixture();
  try {
    expect((await session.execute({kind: "pivot.create", sheetId: id, name: "Report", anchor: {row: 9, col: 0},
      source: {kind: "range", sheetId: id, range: area(0, 0, 5, 1), fieldIds: ["label", "amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["label"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 11, hidden: true}]});
    session.goTo("A10:B13");
    expect(session.cutSelection()).toMatchObject({status: "cut", text: "h\tSum\nx\t120\ny\t80\nGrand Total\t200", clipboard: {mode: "copy", rows: 4, cols: 2}});
    expect(session.snapshot().clipboard?.packed).toBeUndefined();
    session.goTo("E20");
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().selection.ranges).toEqual([area(19, 4, 22, 5)]);
    expect(session.snapshot().workbook.cells(id, area(19, 4, 22, 5)).map(({cell}) => cell.input)).toEqual(["h", "Sum", "x", "120", "y", "80", "Grand Total", "200"]);
  } finally {session.dispose();}
});


it("FC1 hidden-column TSV packs every visible column run before and after Alt+; with portable paste parity", async () => {
  const session = await fixture();
  try {
    expect((await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 1, hidden: true}]})).status).toBe("committed");
    const plain = session.copySelection(), documents = session.exportClipboardDocuments();
    expect(plain).toMatchObject({status: "copied", text: "x\t21\nx\t41\nx\t61"});
    expect(session.snapshot().clipboard).toEqual({mode: "copy", sheetId: id, range: sourceRange, ranges: [sourceRange], rows: 3, cols: 2, packed: true});
    expect(documents).toHaveLength(1);
    expect([...documents![0].sheet.cells].sort((a, b) => a.row - b.row || a.col - b.col).map(cell => cell.data.content)).toEqual([
      {kind: "literal", input: "x", value: "x", source: {kind: "text"}}, {kind: "literal", input: "21", value: {kind: "number", value: 21}},
      {kind: "literal", input: "x", value: "x", source: {kind: "text"}}, {kind: "literal", input: "41", value: {kind: "number", value: 41}},
      {kind: "literal", input: "x", value: "x", source: {kind: "text"}}, {kind: "literal", input: "61", value: {kind: "number", value: 61}},
    ]);
    expect(session.selectVisibleCells()).toEqual({ok: true});
    expect(session.snapshot().selection.ranges).toHaveLength(6);
    expect(session.copySelection()).toEqual(plain);
    expect(session.exportClipboardDocuments()).toEqual(documents);
    session.goTo("E10");
    expect((await session.pasteClipboard()).status).toBe("committed");
    expect(session.snapshot().selection.ranges).toEqual([area(9, 4, 11, 5)]);
    const target = createWorkbookSession({rows: 40, cols: 10}, error => {throw error;});
    try {
      target.goTo("E10");
      expect((await target.pasteClipboardDocuments(JSON.parse(JSON.stringify(documents)))).status).toBe("committed");
      expect(target.snapshot().selection.ranges).toEqual([area(9, 4, 11, 5)]);
      const expected = ["x", "21", "x", "41", "x", "61"];
      expect(session.snapshot().workbook.cells(id, area(9, 4, 11, 5)).map(({cell}) => cell.input)).toEqual(expected);
      expect(target.snapshot().workbook.cells(id, area(9, 4, 11, 5)).map(({cell}) => cell.input)).toEqual(expected);
      const content = (book: ReturnType<typeof session.snapshot>["workbook"]) => book.document().sheets[id].cells
        .filter(cell => cell.row >= 9 && cell.row <= 11 && cell.col >= 4 && cell.col <= 5).map(cell => cell.data.content);
      expect(content(target.snapshot().workbook)).toEqual(content(session.snapshot().workbook));
      expect(content(target.snapshot().workbook)).toHaveLength(6);
    } finally {target.dispose();}
  } finally {session.dispose();}
});
