import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
const id = "sheet-1";
const area = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const options = {mode: "formats" as const, operation: "none" as const, transpose: false, skipBlanks: false};
async function fixture(firstHidden = false) {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  expect((await session.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 2, input: "c"}, {row: 0, col: 3, input: "d"}, {row: 0, col: 4, input: "keep"}]},
    {kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 2, size: 130}, {index: 3, size: 80}]},
    {kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: firstHidden ? 2 : 3, hidden: true}]},
    {kind: "outline.create", sheetId: id, axis: "column", start: 2, end: 3, collapsed: false},
    {kind: "cells.formatRanges", sheetId: id, ranges: [area(0, 2, 1048575, 2)], format: {bgColor: "#ffff00"}},
  ]})).status).toBe("committed");
  session.goTo("C:D"); expect(session.copySelection()).toMatchObject({status: "copied", clipboard: {axis: "columns"}});
  return session;
}
it.each(["local", "portable"])("%s Formats routes whole columns from E3 to E1 with read-model metadata and exact single-entry history", async kind => {
  const session = await fixture();
  try {
    const exported = JSON.parse(JSON.stringify(session.exportClipboardDocuments())); expect(exported).toHaveLength(1);
    session.goTo("E:F"); session.select(id, {...session.snapshot().selection, activeCell: {row: 2, col: 4}});
    const before = session.snapshot(), depth = before.history.undoDepth;
    expect((await (kind === "portable" ? session.pasteSpecialDocuments(exported, options) : session.pasteSpecial(options))).status).toBe("committed");
    const after = session.snapshot(), sheet = after.workbook.sheet(id)!;
    expect(sheet.columnWidths).toEqual({2: 130, 3: 80, 4: 130, 5: 80});
    expect(sheet.hiddenColumns).toEqual({3: true, 5: true});
    expect(sheet.columnGroups).toEqual([{id: "outline-2", start: 2, end: 5, collapsed: false}]);
    expect(after.workbook.cell(id, {row: 0, col: 4})?.value).toBe("keep");
    expect(after.selection).toEqual({activeCell: {row: 0, col: 4}, ranges: [{...area(0, 4, 9, 5), whole: "columns"}]});
    expect(after.history.undoDepth).toBe(depth + 1);
    expect((await session.undo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
    expect((await session.redo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(session.snapshot().selection).toEqual(after.selection);
  } finally {session.dispose();}
});
it("Formats moves focus from newly hidden E to visible F, including unchanged repeat paste", async () => {
  const session = await fixture(true);
  try {
    session.goTo("E:F");
    expect((await session.pasteSpecial(options)).status).toBe("committed");
    expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 5}, ranges: [{...area(0, 4, 9, 5), whole: "columns"}]});
    session.select(id, {...session.snapshot().selection, activeCell: {row: 2, col: 4}});
    expect((await session.pasteSpecial(options)).status).toBe("unchanged");
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 5});
  } finally {session.dispose();}
});
it("Formats and Values tile exact whole-column multiples and paste once for nonmultiples", async () => {
  for (const mode of ["formats", "values"] as const) for (const selection of ["E:H", "E:G"]) {
    const session = await fixture();
    try {
      session.goTo(selection); session.select(id, {...session.snapshot().selection, activeCell: {row: 2, col: 6}});
      const before = session.snapshot();
      expect((await session.pasteSpecial({...options, mode})).status).toBe("committed");
      expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
      expect(session.snapshot().selection.ranges).toEqual([{...area(0, 4, 9, selection === "E:H" ? 7 : 5), whole: "columns"}]);
      if (mode === "formats") expect(session.snapshot().workbook.sheet(id)?.columnWidths).toEqual(selection === "E:H" ? {2: 130, 3: 80, 4: 130, 5: 80, 6: 130, 7: 80} : {2: 130, 3: 80, 4: 130, 5: 80});
      else expect([4, 5, 6, 7].map(col => session.snapshot().workbook.cell(id, {row: 0, col})?.value ?? null)).toEqual(selection === "E:H" ? ["c", "d", "c", "d"] : ["c", "d", null, null]);
    } finally {session.dispose();}
  }
});
it("columns capture refuses whole-row selection and interior single cell without publication", async () => {
  const session = await fixture();
  try {for (const selection of ["4:4", "E5"]) {
    session.goTo(selection); const before = session.snapshot();
    expect(await session.pasteSpecial(options)).toMatchObject({status: "rejected", code: "invalidRangePaste", message: "Axis paste must start at the worksheet edge."});
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().selection).toBe(before.selection);
  }} finally {session.dispose();}
});
it.each(["validation", "values"] as const)("%s finite carve-out routes C:D from active E3 to literal E1/G1 tiles and preserves cells beyond the capture", async mode => {
  const session = createWorkbookSession({rows: 4, cols: 10}, () => {});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 2, input: "2"}, {row: 0, col: 3, input: "3"},
        {row: 0, col: 4, input: "10"}, {row: 0, col: 5, input: "20"}, {row: 0, col: 6, input: "30"}, {row: 0, col: 7, input: "40"}]},
      {kind: "dataValidation.create", sheetId: id, definition: {ranges: [area(0, 2, 0, 3)], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "warn"}},
    ]})).status).toBe("committed");
    session.goTo("C:D"); expect(session.copySelection()).toMatchObject({status: "copied", clipboard: {axis: "columns", rows: 4, cols: 2}});
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: id, writes: [{row: 9, col: 4, input: "keep"}, {row: 9, col: 6, input: "keep"}]},
      {kind: "dataValidation.create", sheetId: id, definition: {ranges: [area(9, 4, 9, 7)], condition: {kind: "list", source: {kind: "literal", values: ["keep"]}}, allowBlank: true, invalidBehavior: "warn"}},
    ]})).status).toBe("committed");
    session.goTo("E:H"); session.select(id, {...session.snapshot().selection, activeCell: {row: 2, col: 4}});
    const before = session.snapshot();
    expect((await session.pasteSpecial({...options, mode, operation: mode === "values" ? "add" : "none"})).status).toBe("committed");
    const after = session.snapshot(), rules = after.workbook.document().sheets[id].dataValidationRules;
    expect(after.selection).toEqual({activeCell: {row: 0, col: 4}, ranges: [{...area(0, 4, 9, 7), whole: "columns"}]});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(after.workbook.document().sheets[id].cells).toHaveLength(mode === "values" ? 20 : 8);
    expect([4, 5, 6, 7].map(col => after.workbook.cell(id, {row: 0, col})?.value)).toEqual(
      mode === "values" ? [{kind: "number", value: 12}, {kind: "number", value: 23}, {kind: "number", value: 32}, {kind: "number", value: 43}]
        : [{kind: "number", value: 10}, {kind: "number", value: 20}, {kind: "number", value: 30}, {kind: "number", value: 40}]);
    expect([4, 5, 6, 7].map(col => after.workbook.cell(id, {row: 2, col})?.value ?? null)).toEqual(mode === "values"
      ? [{kind: "number", value: 0}, {kind: "number", value: 0}, {kind: "number", value: 0}, {kind: "number", value: 0}]
      : [null, null, null, null]);
    expect([4, 6].map(col => after.workbook.cell(id, {row: 9, col})?.value)).toEqual(["keep", "keep"]);
    expect(rules).toHaveLength(mode === "validation" ? 3 : 2);
    expect(rules?.map(rule => rule.ranges)).toEqual(mode === "validation"
      ? [[area(0, 2, 0, 3)], [area(9, 4, 9, 7)], [area(0, 4, 0, 7)]]
      : [[area(0, 2, 0, 3)], [area(9, 4, 9, 7)]]);
    if (mode === "validation") {
      expect([4, 5, 6, 7].map(col => after.workbook.dataValidation(id, {row: 0, col})?.rule.condition)).toEqual([
        {kind: "boolean"}, {kind: "boolean"}, {kind: "boolean"}, {kind: "boolean"}]);
      expect(after.workbook.dataValidation(id, {row: 2, col: 4})).toBeNull();
    }
    expect((await session.undo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
    expect((await session.redo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(session.snapshot().selection).toEqual(after.selection);
  } finally {session.dispose();}
});
it.each(["validation", "values"] as const)("%s finite carve-out rejects a non-matching whole-row target without publication", async mode => {
  const session = await fixture();
  try {
    session.goTo("4:4"); const before = session.snapshot();
    expect(await session.pasteSpecial({...options, mode, operation: mode === "values" ? "add" : "none"})).toMatchObject({
      status: "rejected", code: "invalidRangePaste", message: "Axis paste must start at the worksheet edge."});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().selection).toBe(before.selection);
    expect(session.snapshot().history).toEqual(before.history);
  } finally {session.dispose();}
});
it("format painter from column selection stays finite and retains destination dimensions, visibility and outline", async () => {
  const session = await fixture();
  try {
    expect(session.captureFormatPainter().status).toBe("captured"); expect(session.snapshot().formatPainter?.axis).toBeUndefined();
    session.goTo("E1"); const before = session.snapshot().workbook.sheet(id)!;
    expect((await session.paintFormats()).status).toBe("committed");
    const after = session.snapshot().workbook.sheet(id)!;
    expect(after.columnWidths).toEqual(before.columnWidths); expect(after.hiddenColumns).toEqual(before.hiddenColumns); expect(after.columnGroups).toEqual(before.columnGroups);
    expect(session.snapshot().workbook.authoredFormat(id, {row: 9, col: 4})).toEqual({bgColor: "#ffff00"});
    expect(session.snapshot().workbook.document().sheets[id].cells).toHaveLength(12);
  } finally {session.dispose();}
});
it.each(["formats", "values"] as const)("%s sparse 1000-row axis paste commits all 150 tiles as one history entry", async mode => {
  const session = createWorkbookSession({rows: 1000, cols: 400}, () => {});
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 2, input: "source"}]},
      {kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 2, size: 130}]},
    ]})).status).toBe("committed");
    session.goTo("C:D"); expect(session.copySelection().status).toBe("copied"); session.goTo("E:KR");
    const before = session.snapshot();
    expect((await session.pasteSpecial({...options, mode})).status).toBe("committed");
    const after = session.snapshot();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(after.selection).toEqual({activeCell: {row: 0, col: 4}, ranges: [{...area(0, 4, 999, 303), whole: "columns"}]});
    const cells = after.workbook.document().sheets[id].cells;
    if (mode === "formats") {
      expect(Object.keys(after.workbook.sheet(id)!.columnWidths)).toHaveLength(151);
      expect([4, 5, 302, 303].map(col => after.workbook.sheet(id)!.columnWidths[col] ?? null)).toEqual([130, null, 130, null]);
      expect(Array.from({length: 150}, (_, tile) => after.workbook.sheet(id)!.columnWidths[4 + tile * 2] ?? null)).toEqual(Array(150).fill(130));
      expect(Array.from({length: 150}, (_, tile) => after.workbook.sheet(id)!.columnWidths[5 + tile * 2] ?? null)).toEqual(Array(150).fill(null));
      expect(cells).toHaveLength(1);
    } else {
      expect(cells).toHaveLength(151);
      expect(Array.from({length: 150}, (_, tile) => after.workbook.cell(id, {row: 0, col: 4 + tile * 2})?.value ?? null)).toEqual(Array(150).fill("source"));
      expect(Array.from({length: 150}, (_, tile) => after.workbook.cell(id, {row: 0, col: 5 + tile * 2})?.value ?? null)).toEqual(Array(150).fill(null));
      expect([4, 5, 302, 303].map(col => after.workbook.cell(id, {row: 0, col})?.value ?? null)).toEqual(["source", null, "source", null]);
      expect(cells.filter(cell => cell.col >= 4).map(cell => cell.data.content)).toEqual(Array(150).fill({kind: "literal", input: "source", value: "source", source: {kind: "text"}}));
    }
    expect((await session.undo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
    expect((await session.redo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(session.snapshot().selection).toEqual(after.selection);
  } finally {session.dispose();}
});
it.each(["formats", "values"] as const)("%s rows 4:5 uses the selection edge, tiles 20:23, and pastes once for a nonmultiple with one-entry undo/redo", async mode => {
  for (const selection of ["20:23", "20:22"]) {
    const session = createWorkbookSession({rows: 30, cols: 10}, () => {});
    try {
      expect((await session.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId: id, writes: [{row: 3, col: 0, input: "row4"}, {row: 4, col: 0, input: "row5"}]},
        {kind: "sheet.setDimensions", sheetId: id, axis: "row", writes: [{index: 3, size: 40}, {index: 4, size: 30}]},
      ]})).status).toBe("committed");
      session.goTo("4:5"); expect(session.copySelection()).toMatchObject({status: "copied", clipboard: {axis: "rows"}});
      session.goTo(selection); session.select(id, {...session.snapshot().selection, activeCell: {row: 21, col: 3}});
      const before = session.snapshot();
      expect((await session.pasteSpecial({...options, mode})).status).toBe("committed");
      const after = session.snapshot();
      expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
      expect(after.selection).toEqual({activeCell: {row: 19, col: 0}, ranges: [{...area(19, 0, selection === "20:23" ? 22 : 20, 9), whole: "rows"}]});
      if (mode === "formats") expect(after.workbook.sheet(id)!.rowHeights).toEqual(selection === "20:23" ? {3: 40, 4: 30, 19: 40, 20: 30, 21: 40, 22: 30} : {3: 40, 4: 30, 19: 40, 20: 30});
      else expect([19, 20, 21, 22].map(row => after.workbook.cell(id, {row, col: 0})?.value ?? null)).toEqual(selection === "20:23" ? ["row4", "row5", "row4", "row5"] : ["row4", "row5", null, null]);
      expect((await session.undo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
      expect((await session.redo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(session.snapshot().selection).toEqual(after.selection);
    } finally {session.dispose();}
  }
});
