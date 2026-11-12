import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Text to Columns must use the current session");});
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookTextToColumnsReadModel as read, getWorkbookTextToColumnsAvailability, prepareWorkbookTextToColumns, type WorkbookTextToColumnsCommand} from "../workbook-text-to-columns";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1";
const select = (session: ReturnType<typeof createWorkbookSession>, start = {row: 0, col: 0}, end = start) => session.select(sheetId, {activeCell: start, ranges: [{start, end}]});
async function fixture(rows = ['Tea,"Rabat, Morocco",12', "Coffee,Casablanca,8"]) {
  const session = createWorkbookSession({rows: 2, cols: 2, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: rows.map((input, row) => ({row, col: 0, input}))});
  select(session, {row: 0, col: 0}, {row: rows.length - 1, col: 0});
  return session;
}
it("previews quoted columns and commits one undoable document and selection change", async () => {
  const session = await fixture();
  try {
    const before = session.snapshot(), model = read(before);
    expect(getWorkbookTextToColumnsAvailability(before)).toBe(true);
    expect(model.input).toEqual({allowOverwrite: false, delimiter: ",", quote: "double", destination: {anchor: "A1", sheetId}});
    expect(model.destinationRange).toEqual({start: {row: 0, col: 0}, end: {row: 1, col: 2}});
    expect(model).toMatchObject({canApply: true, sourceRangeLabel: "A1:A2", destinationRangeLabel: "Sheet1!A1:C2", overwriteCount: 0,
      preview: {rowCount: 2, columnCount: 3, rows: [["Tea", "Rabat, Morocco", "12"], ["Coffee", "Casablanca", "8"]]}});
    expect((await session.execute(model.command!)).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.cell(sheetId, {row: 0, col: 1})?.value).toBe("Rabat, Morocco");
    expect(after.workbook.cell(sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 8});
    expect(after.selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 1, col: 2}}]);
    expect(after.workbook.document().defaultGrid).toEqual({rows: 2, cols: 3});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(session.snapshot().selection).toEqual(after.selection);
  } finally {session.dispose();}
});
it("requires overwrite permission, preserves formatting, and rejects stale commands", async () => {
  const session = await fixture(["Tea,12"]);
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "keep"}]});
    await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {bold: true, bgColor: "#ffee88"}}]});
    expect(read(session.snapshot())).toMatchObject({canApply: false, errorCode: "overwriteRequired", overwriteCount: 1, overwriteFirstCellLabel: "B1"});
    const allowed = read(session.snapshot(), {allowOverwrite: true}).command!;
    const denied: WorkbookTextToColumnsCommand = {...allowed, input: {...allowed.input, allowOverwrite: false}};
    const before = session.snapshot();
    expect(await session.execute(denied)).toMatchObject({status: "rejected", code: "overwriteRequired"});
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
    expect((await session.execute(allowed)).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})).toMatchObject({value: {kind: "number", value: 12}, format: {bold: true, bgColor: "#ffee88"}});
    const after = session.snapshot();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(after.selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 0, col: 1}}]);
    expect(after.workbook.cell(sheetId, {row: 0, col: 0})?.value).toBe("Tea");
    expect(await session.execute(allowed)).toMatchObject({status: "rejected", code: "staleRevision"});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});
it("writes across sheets, clears missing fields, and recalculates output references", async () => {
  const session = await fixture(["2|3|4", "5|6"]);
  try {
    await session.execute({kind: "sheet.create", name: "Output"});
    await session.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 2, col: 3, input: "stale"}, {row: 3, col: 3, input: "stale too"}, {row: 0, col: 0, input: "=SUM(B3:D4)"}]});
    const model = read(session.snapshot(), {delimiter: "|", quote: "none", allowOverwrite: true, destination: {sheetId: "sheet-2", anchor: "$B$3"}});
    expect((await session.execute(model.command!)).status).toBe("committed");
    const after = session.snapshot();
    expect(model.preview.rows).toEqual([["2", "3", "4"], ["5", "6"]]);
    expect(after.activeSheetId).toBe("sheet-2");
    expect(after.selection).toEqual({activeCell: {row: 2, col: 1}, ranges: [{start: {row: 2, col: 1}, end: {row: 3, col: 3}}]});
    for (const [row, col, value] of [[2, 1, 2], [2, 3, 4], [3, 1, 5], [3, 2, 6]])
      expect(after.workbook.cell("sheet-2", {row, col})?.value).toEqual({kind: "number", value});
    expect(after.workbook.sheets.find(sheet => sheet.id === "sheet-2")).toMatchObject({rows: 4, columns: 4});
    expect(after.workbook.cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 20});
    expect(after.workbook.cell("sheet-2", {row: 3, col: 3})).toBeUndefined();
  } finally {session.dispose();}
});
it("rolls back writes and grid growth when output validation rejects a field", async () => {
  const session = await fixture(["Tea,Maybe,Extra"]);
  try {
    await session.execute({kind: "workbook.ensureGrid", rows: 3, cols: 4});
    expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 2, col: 3}, end: {row: 2, col: 3}}], allowBlank: false, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "literal", values: ["Yes", "No"]}}}})).status).toBe("committed");
    const model = read(session.snapshot(), {destination: {sheetId, anchor: "C3"}}), before = session.snapshot();
    expect(model.canApply).toBe(true);
    expect(await session.execute(model.command!)).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
  } finally {session.dispose();}
});
it("rejects merged sources, malformed text, invalid destinations, and blank spill-child writes", async () => {
  const session = await fixture(['"a,b']);
  try {
    expect(read(session.snapshot(), {destination: {sheetId, anchor: "B3"}})).toMatchObject({errorCode: "unterminatedQuote", errorRowLabel: "A1", destinationRangeLabel: "Sheet1!B3"});
    expect(read(session.snapshot(), {destination: {sheetId, anchor: "bad"}})).toMatchObject({errorCode: "invalidDestination"});
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: ","}, {row: 0, col: 2, input: "=SEQUENCE(1,2,10,5)"}]});
    const before = session.snapshot(), input = {delimiter: ",", quote: "double" as const, allowOverwrite: true, destination: {sheetId, anchor: "D1"}};
    expect(read(before, input)).toMatchObject({canApply: false, command: null, errorCode: "spillChildDestination", overwriteCount: 1});
    expect(await session.execute({kind: "session.textToColumns", expectedRevision: before.workbook.revision,
      source: {sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}}, input})).toMatchObject({status: "rejected", code: "spillChildDestination"});
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 2})?.input).toBe("=SEQUENCE(1,2,10,5)");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 3})).toMatchObject({value: {kind: "number", value: 15}, spill: {kind: "child", anchor: {row: 0, col: 2}}});
    await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, mode: "all", coveredContent: "reject"});
    expect(read(session.snapshot())).toMatchObject({errorCode: "mergedCells"});
  } finally {session.dispose();}
});
it("preserves newer navigation and clipboard and keeps no-op history empty", async () => {
  const session = await fixture(["Tea"]);
  try {
    await session.clearHistory(); session.copySelection();
    const command = read(session.snapshot()).command!;
    expect(await session.execute(command)).toMatchObject({status: "unchanged"});
    expect(session.snapshot().clipboard).toBeNull(); expect(session.snapshot().history.undoDepth).toBe(0);
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Tea,12"}]});
    const pending = session.execute(read(session.snapshot()).command!);
    select(session, {row: 1, col: 0}); session.copySelection(); const clipboard = session.snapshot().clipboard;
    expect((await pending).status).toBe("committed");
    expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 0}); expect(session.snapshot().clipboard).toBe(clipboard);
    select(session); const next = session.execute(read(session.snapshot()).command!); session.beginEdit("draft");
    expect(await next).toMatchObject({status: "rejected", code: "editing"});
  } finally {session.dispose();}
});
it("bounds the rectangular output while parsing a wide source", async () => {
  const session = await fixture([Array(10_001).fill("x").join(","), ...Array(9).fill("")]);
  try {expect(read(session.snapshot())).toMatchObject({canApply: false, errorCode: "destinationTooLarge"});}
  finally {session.dispose();}
});

it("routes empty output through Pivot ownership checks instead of skipping generated cells", async () => {
  const session = await fixture(["Region", "East", "West"]);
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "Sales"}, {row: 1, col: 1, input: "20"}, {row: 2, col: 1, input: "30"}, {row: 4, col: 0, input: ","}]});
    expect((await session.execute({kind: "pivot.createOnNewSheet", name: "Report", sheetName: "Report", source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    select(session, {row: 4, col: 0});
    const model = read(session.snapshot(), {allowOverwrite: true, destination: {sheetId: "sheet-2", anchor: "A1"}});
    expect(model.canApply).toBe(true);
    const before = session.snapshot();
    expect(await session.execute(model.command!)).toMatchObject({status: "rejected"});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
  } finally {session.dispose();}
});

it("retains the captured revision in concrete writes so delayed preparation cannot apply stale text", async () => {
  const session = await fixture(["Tea,12"]);
  try {
    const before = session.snapshot(), prepared = prepareWorkbookTextToColumns(before, read(before).command!);
    if (prepared.status !== "prepared") throw new Error("Expected preparation");
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "changed"}]});
    const changed = session.snapshot().workbook;
    expect(await session.execute(prepared.operation)).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(session.snapshot().workbook).toBe(changed);
  } finally {session.dispose();}
});


it("rejects invalid source and delimiter states and anchors parse errors to the requested sheet", async () => {
  const session = await fixture(["a,b"]);
  try {
    select(session, {row: 0, col: 0}, {row: 0, col: 1});
    expect(read(session.snapshot()).errorCode).toBe("multipleColumns");
    select(session); expect(read(session.snapshot(), {delimiter: ""}).errorCode).toBe("invalidDelimiter");
    expect(read(session.snapshot(), {delimiter: '"'}).errorCode).toBe("delimiterMatchesQuote");
    await session.execute({kind: "sheet.create", name: "Output"});
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: '"a,b'}]});
    expect(read(session.snapshot(), {destination: {sheetId: "sheet-2", anchor: "B3"}})).toMatchObject({canApply: false,
      destinationRange: {start: {row: 2, col: 1}, end: {row: 2, col: 1}}, destinationRangeLabel: "Output!B3", errorCode: "unterminatedQuote", errorRowLabel: "A1"});
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "a,b"}]});
    await session.execute({kind: "workbook.ensureGrid", rows: 3, cols: 3});
    expect((await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 2, col: 1}, end: {row: 2, col: 2}}, mode: "all", coveredContent: "reject"})).status).toBe("committed");
    expect(read(session.snapshot(), {destination: {sheetId, anchor: "B3"}}).errorCode).toBe("mergedCells");
  } finally {session.dispose();}
});
it("bounds source rows before both preview and command execution", async () => {
  const session = createWorkbookSession({rows: 10_001, cols: 2}, () => {});
  try {
    await session.pasteText("a,b"); select(session, {row: 0, col: 0}, {row: 10_000, col: 0});
    const before = session.snapshot();
    expect(getWorkbookTextToColumnsAvailability(before)).toBe(false);
    expect(read(before)).toMatchObject({canApply: false, command: null, errorCode: "sourceTooLarge"});
    expect(await session.execute({kind: "session.textToColumns", expectedRevision: before.workbook.revision,
      source: {sheetId, range: before.selection.ranges[0]}, input: {delimiter: ",", quote: "double", allowOverwrite: false, destination: {sheetId, anchor: "A1"}}})).toMatchObject({status: "rejected", code: "sourceTooLarge"});
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toEqual(before.history);
  } finally {session.dispose();}
});

it("detects high-row existing cells and preserves their formats through overwrite and history", async () => {
  const row = 262145, session = createWorkbookSession({rows: row + 2, cols: 4}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Tea,12"}, {row, col: 2, input: "keep"}]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [{row, col: 2, format: {bold: true, bgColor: "#ffee88"}}]})).status).toBe("committed");
    select(session);
    const destination = {sheetId, anchor: "B262146"};
    expect(read(session.snapshot(), {destination})).toMatchObject({canApply: false, errorCode: "overwriteRequired", overwriteCount: 1, overwriteFirstCellLabel: "C262146"});
    const before = session.snapshot(), model = read(before, {destination, allowOverwrite: true});
    expect(model).toMatchObject({canApply: true, destinationRangeLabel: "Sheet1!B262146:C262146", overwriteCount: 1});
    expect((await session.execute(model.command!)).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.cell(sheetId, {row, col: 1})?.value).toBe("Tea");
    expect(after.workbook.cell(sheetId, {row, col: 2})).toMatchObject({value: {kind: "number", value: 12}, format: {bold: true, bgColor: "#ffee88"}});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(before.workbook.cell(sheetId, {row, col: 2})?.input).toBe("keep");
  } finally {session.dispose();}
});

it("keeps the destination on its own sheet: a sheet-qualified starting cell is rejected", async () => {
  const session = await fixture();
  try {
    await session.createSheet("Data 2"); select(session);
    for (const anchor of ["'Data 2'!A1", "Sheet1!C1"])
      expect(read(session.snapshot(), {delimiter: ",", quote: "double", allowOverwrite: true, destination: {sheetId, anchor}}))
        .toMatchObject({canApply: false, errorCode: "invalidDestination", command: null});
  } finally {session.dispose();}
});
it("defaults to the delimiter sniffed from the source cells, and an explicit delimiter overrides it", async () => {
  const semicolons = await fixture(["Prix;Taux", "1,5;2,5", "3,25;4,75"]), pipes = await fixture(["a|b|c", "d|e|f"]), plain = await fixture(["Tea", "Coffee"]);
  try {
    // The French decimal comma is consistent too, but the semicolon splits every record.
    expect(read(semicolons.snapshot())).toMatchObject({input: {delimiter: ";"}, preview: {columnCount: 2, rows: [["Prix", "Taux"], ["1,5", "2,5"], ["3,25", "4,75"]]}});
    expect(read(semicolons.snapshot(), {delimiter: ","})).toMatchObject({input: {delimiter: ","}, preview: {columnCount: 3, rows: [["Prix;Taux"], ["1", "5;2", "5"], ["3", "25;4", "75"]]}});
    expect(read(pipes.snapshot()).input.delimiter).toBe("|");
    // Nothing splits: the comma default stands.
    expect(read(plain.snapshot()).input.delimiter).toBe(",");
  } finally {semicolons.dispose(); pipes.dispose(); plain.dispose();}
});

it.each(["finite", "header"] as const)("previews and converts a %s column selection without sending selection metadata to the reference reader", async kind => {
  const session = createWorkbookSession({rows: 20, cols: 26}, () => {});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "a,b"}]})).status).toBe("committed");
    if (kind === "header") await session.selectHeader(sheetId, {kind: "column", index: 2});
    else session.goTo("C1:C20");
    const model = read(session.snapshot());
    expect(model.canApply).toBe(true);
    expect(model.preview).toEqual({rowCount: 20, columnCount: 2, rows: [["a", "b"], [""], [""], [""], [""], [""], [""], [""]], rowsTruncated: true, columnsTruncated: false});
    expect((await session.execute(model.command!)).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 2})?.input).toBe("a");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 3})?.input).toBe("b");
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 2}, end: {row: 19, col: 3}}]);
  } finally {session.dispose();}
});

it("French Values number previews locale text and Text to Columns commits a numeric SUM operand with exact history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}}, error => {throw error;});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=1/2"}, {row: 3, col: 4, input: "=SOMME(E3)"}]});
    session.goTo("A1"); session.copySelection(); session.goTo("C3");
    expect((await session.pasteSpecial({mode: "values", operation: "none", skipBlanks: false, transpose: false})).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 2})).toMatchObject({input: "0.5", value: {kind: "number", value: 0.5}});
    expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 2})).not.toHaveProperty("source");
    const before = session.snapshot(), model = read(before, {delimiter: ";", destination: {sheetId, anchor: "E3"}});
    expect(model.preview).toEqual({rowCount: 1, columnCount: 1, rows: [["0,5"]], rowsTruncated: false, columnsTruncated: false});
    expect(model.canApply).toBe(true);
    expect((await session.execute(model.command!)).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.cell(sheetId, {row: 2, col: 4})?.value).toEqual({kind: "number", value: 0.5});
    expect(after.workbook.cell(sheetId, {row: 3, col: 4})?.value).toEqual({kind: "number", value: 0.5});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(session.snapshot().selection).toEqual(after.selection);
  } finally {session.dispose();}
});
