import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must not load the legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use the current session");});
import {createWorkbookSession, createWorkbookDataValidationEditor, getWorkbookValidationControlReadModel} from "../runtime";
const make = () => createWorkbookSession({rows: 10, cols: 6}, error => {throw error;});
const sheetId = "sheet-1";

it("keeps rejected list edits open with their message and accepts a corrected draft", async () => {
  const session = make();
  try {
    await createWorkbookDataValidationEditor(session).dispatchCommand({kind: "applyListRule", values: ["Yes", "No"], errorMessage: {message: "Choose Yes or No."}});
    const before = session.snapshot();
    session.beginEdit("Maybe");
    expect(session.snapshot().editing?.input).toBe("Maybe");
    expect((await session.commitEditAndNavigate("down"))?.status).toBe("rejected");
    expect(session.snapshot().editing).toMatchObject({input: "Maybe", cell: {row: 0, col: 0}});
    expect(session.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {constraint: "list", message: {message: "Choose Yes or No."}}});
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
    session.setEditInput("Yes");
    expect((await session.commitEdit())?.status).toBe("committed");
    expect(session.snapshot().editing).toBeNull();
    expect(session.snapshot().validationFeedback).toBeNull();
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("Yes");
  } finally {session.dispose();}
});

it("accepts warning-mode edits and clears feedback when choosing a valid dropdown value", async () => {
  const session = make();
  try {
    session.goTo("B2");
    await createWorkbookDataValidationEditor(session).dispatchCommand({kind: "applyListRule", values: ["North"], invalidBehavior: "warn", errorMessage: {message: "Use North when possible."}});
    session.beginEdit("West");
    expect((await session.commitEdit())?.status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.input).toBe("West");
    expect(session.snapshot().validationFeedback).toMatchObject({kind: "warning", issue: {row: 1, col: 1, message: {message: "Use North when possible."}}});
    const dropdown = getWorkbookValidationControlReadModel(session.snapshot())!;
    expect((await session.execute(dropdown.options[0].command)).status).toBe("committed");
    expect(session.snapshot().validationFeedback).toBeNull();
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.input).toBe("North");
  } finally {session.dispose();}
});

it("keeps checkbox edit, paste and clear rejections atomic while allowing warning clears", async () => {
  const session = make();
  try {
    session.goTo("A1:A2");
    const editor = createWorkbookDataValidationEditor(session);
    await editor.dispatchCommand({kind: "applyCheckboxRule", allowBlank: false, invalidBehavior: "reject"});
    session.beginEdit("TRUE"); expect((await session.commitEdit())?.status).toBe("committed");
    const before = session.snapshot();
    session.beginEdit("maybe"); expect((await session.commitEdit())?.status).toBe("rejected");
    expect(session.snapshot().editing?.input).toBe("maybe");
    expect(session.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {constraint: "boolean"}});
    session.cancelEdit(); session.goTo("A2");
    expect((await session.pasteText("maybe"))).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 0})).toBeUndefined();
    session.goTo("A1");
    expect(await session.clearSelection("content")).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("TRUE");
    expect(await editor.dispatchCommand({kind: "applyCheckboxRule", allowBlank: false, invalidBehavior: "warn"})).toEqual({ok: true, changed: true});
    expect((await session.clearSelection("content")).status).toBe("committed");
    expect(session.snapshot().validationFeedback).toMatchObject({kind: "warning", issue: {constraint: "boolean"}});
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input ?? "").toBe("");
  } finally {session.dispose();}
});

it("propagates values-only paste rejection and warning through session command dispatch", async () => {
  const session = make();
  try {
    await session.pasteText("old");
    await createWorkbookDataValidationEditor(session).dispatchCommand({kind: "applyListRule", values: ["old"]});
    session.goTo("B1");
    await createWorkbookDataValidationEditor(session).dispatchCommand({kind: "applyListRule", values: ["allowed"]});
    session.goTo("A1"); session.copySelection(); session.goTo("B1");
    const before = session.snapshot();
    const options = {mode: "values" as const, operation: "none" as const, transpose: false, skipBlanks: false};
    expect(await session.pasteSpecial(options)).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(await session.execute({kind: "session.pasteSpecial", options})).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(session.snapshot().validationFeedback).toMatchObject({kind: "error", issue: {row: 0, col: 1}});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})).toBeUndefined();
    session.goTo("B2");
    await createWorkbookDataValidationEditor(session).dispatchCommand({kind: "applyListRule", values: ["allowed"], invalidBehavior: "warn", errorMessage: {message: "Paste uses a non-standard value."}});
    expect((await session.execute({kind: "session.pasteSpecial", options})).status).toBe("committed");
    expect(session.snapshot().validationFeedback).toMatchObject({kind: "warning", issue: {message: {message: "Paste uses a non-standard value."}}});
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.input).toBe("old");
  } finally {session.dispose();}
});

it("applies a list rule, exposes semantic dropdown commands and undoes choice then rule", async () => {
  const session = make();
  try {
    session.goTo("B2:B4");
    const before = session.snapshot().workbook.document();
    const editor = createWorkbookDataValidationEditor(session);
    expect(await editor.dispatchCommand({kind: "applyListRule", values: ["Open", "Closed"], allowBlank: false, inputMessage: {title: "Status", message: "Choose Open or Closed."}})).toEqual({ok: true, changed: true});
    expect(editor.read()?.activeRule).toMatchObject({condition: {kind: "list", source: {kind: "literal", values: ["Open", "Closed"]}}, ranges: [{start: {row: 1, col: 1}, end: {row: 3, col: 1}}]});
    const authored = session.snapshot().workbook.document();
    session.goTo("B3");
    const dropdown = getWorkbookValidationControlReadModel(session.snapshot())!;
    expect(dropdown.options).toMatchObject([{label: "Open", selected: false}, {label: "Closed", selected: false}]);
    expect(dropdown.cell).toEqual({row: 2, col: 1});
    expect(dropdown.sheetId).toBe(sheetId);
    expect(dropdown.inputMessage).toEqual({title: "Status", message: "Choose Open or Closed."});
    expect((await session.execute(dropdown.options[1].command)).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 1})?.input).toBe("Closed");
    const chosen = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(authored);
    expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 1})).toBeUndefined();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); await session.redo(); expect(session.snapshot().workbook.document()).toEqual(chosen);
  } finally {session.dispose();}
});
