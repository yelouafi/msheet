import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookHyperlinkReadModel} from "../workbook-hyperlink";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

const sheetId = "sheet-1", origin = {row: 0, col: 0};

it("replaceAll preserves Paste Values error-looking text and undo redo exact versions", async () => {
  const session = createWorkbookSession({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  const target = {row: 1, col: 0};
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {...origin, input: '=\"#N/A\"'}, {row: 1, col: 1, input: "=ISTEXT(A2)"},
    ]})).status).toBe("committed");
    session.goTo("A1"); session.copySelection(); session.goTo("A2");
    expect((await session.pasteSpecial({mode: "values", operation: "none", transpose: false, skipBlanks: false})).status).toBe("committed");
    const before = session.snapshot();
    expect(before.workbook.document().sheets[sheetId].cells).toHaveLength(3);
    expect(before.workbook.cell(sheetId, target)?.value).toBe("#N/A");
    expect(before.workbook.cellEditorInput(sheetId, target)).toBe("'#N/A");
    expect(before.workbook.cell(sheetId, {row: 1, col: 1})?.value).toBe(true);
    expect(before.history.undoDepth).toBe(2);
    expect(await session.replaceAll({query: "#N/A", replacement: "#n/a", range: {start: target, end: target}}))
      .toEqual({ok: true, replacementCount: 1});
    const after = session.snapshot();
    expect(after.workbook.document().sheets[sheetId].cells).toHaveLength(3);
    expect(after.workbook.cell(sheetId, target)).toMatchObject({input: "'#n/a", value: "#n/a", source: {kind: "text"}});
    expect(after.workbook.cell(sheetId, {row: 1, col: 1})?.value).toBe(true);
    expect(after.history.undoDepth).toBe(3);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().history).toMatchObject({undoDepth: 2, redoDepth: 1});
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().selection).toEqual(after.selection);
    expect(session.snapshot().history).toMatchObject({undoDepth: 3, redoDepth: 0});
    expect(before.workbook.cell(sheetId, target)?.value).toBe("#N/A");
    expect(after.workbook.cell(sheetId, target)?.value).toBe("#n/a");
  } finally {session.dispose();}
});

it("pastes typed NA and a number through the session text clipboard", async () => {
  const session = createWorkbookSession({}, error => {throw error;});
  try {
    expect((await session.pasteText("#N/A\t5")).status).toBe("committed");
    const snapshot = session.snapshot();
    expect(snapshot.workbook.document().sheets[sheetId].cells).toHaveLength(2);
    expect(snapshot.workbook.cell(sheetId, origin)).toMatchObject({input: "#N/A", value: {kind: "error", type: "#N/A"}});
    expect(snapshot.workbook.cell(sheetId, origin)?.source).toBeUndefined();
    expect(snapshot.workbook.cell(sheetId, {row: 0, col: 1})).toMatchObject({input: "5", value: {kind: "number", value: 5}});
    expect(snapshot.selection.ranges).toEqual([{start: origin, end: {row: 0, col: 1}}]);
  } finally {session.dispose();}
});

it("fills down a typed NA literal without converting it to text", async () => {
  const session = createWorkbookSession({}, error => {throw error;});
  try {
    expect((await session.pasteText("#N/A")).status).toBe("committed");
    session.goTo("A1:A3");
    expect((await session.fillSelection({kind: "copy", direction: "down"})).status).toBe("committed");
    const snapshot = session.snapshot();
    expect(snapshot.workbook.document().sheets[sheetId].cells).toHaveLength(3);
    expect([0, 1, 2].map(row => snapshot.workbook.cell(sheetId, {row, col: 0})?.value)).toEqual([
      {kind: "error", type: "#N/A"}, {kind: "error", type: "#N/A"}, {kind: "error", type: "#N/A"},
    ]);
    expect([0, 1, 2].map(row => snapshot.workbook.cellEditorInput(sheetId, {row, col: 0}))).toEqual(["#N/A", "#N/A", "#N/A"]);
  } finally {session.dispose();}
});

it("hyperlink display NA uses text interpretation and survives editor re-entry", async () => {
  const session = createWorkbookSession({}, error => {throw error;});
  try {
    const model = getWorkbookHyperlinkReadModel(session.snapshot(), {
      targetKind: "url", sheetId, targetText: "example.com", displayText: "#N/A", tooltip: "Placeholder",
    });
    expect(model.command).not.toBeNull();
    expect((await session.execute(model.command!)).status).toBe("committed");
    const before = session.snapshot().workbook.document();
    expect(before.sheets[sheetId].cells).toHaveLength(1);
    expect(session.snapshot().workbook.cell(sheetId, origin)).toMatchObject({input: "'#N/A", value: "#N/A", source: {kind: "text"},
      hyperlink: {display: "#N/A", target: "https://example.com/"}});
    session.beginEdit();
    expect(session.snapshot().editing?.input).toBe("'#N/A");
    expect((await session.commitEdit())?.status).toBe("unchanged");
    expect(session.snapshot().workbook.document()).toEqual(before);
  } finally {session.dispose();}
});

it("canonical typed errors publish editor input and undo redo exact versions", async () => {
  const session = createWorkbookSession({}, error => {throw error;});
  try {
    expect((await session.pasteText("old")).status).toBe("committed");
    const before = session.snapshot();
    session.beginEdit("#n/a");
    expect((await session.commitEdit())?.status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.document().sheets[sheetId].cells).toHaveLength(1);
    expect(after.workbook.cell(sheetId, origin)).toMatchObject({input: "#N/A", value: {kind: "error", type: "#N/A"}});
    expect(after.workbook.cell(sheetId, origin)?.source).toBeUndefined();
    session.beginEdit();
    expect(session.snapshot().editing?.input).toBe("#N/A");
    session.cancelEdit();
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(before.workbook.cell(sheetId, origin)?.value).toBe("old");
  } finally {session.dispose();}
});
