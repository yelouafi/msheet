import { expect, it, vi } from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Go To commands must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Go To commands must use the current session");});
import {getWorkbookGoToReadModel} from "../workbook-go-to-read-model";
import { createWorkbookSession } from "../workbook-session";
import { executeWorkbookGoToCommand } from "../workbook-go-to-command";
it("routes every supported navigation descriptor and returns only its semantic outcome", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), sheetId = session.snapshot().activeSheetId;
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "1"}]});
  expect(executeWorkbookGoToCommand(session, {kind: "goTo", target: "C3"})).toEqual({ok: true});
  for (const specialKind of ["currentRegion", "lastCell", "visibleCellsOnly", "constants"] as const)
    expect(executeWorkbookGoToCommand(session, {kind: "goToSpecial", specialKind})).toEqual({ok: true});
  expect(executeWorkbookGoToCommand(session, {kind: "goToSpecial", specialKind: "constants", options: {valueTypes: ["text"]}}))
    .toEqual({ok: false, code: "noMatchingCells"});
  expect(executeWorkbookGoToCommand(session, {kind: "goTo", target: "missing"})).toEqual({ok: false, code: "unknownName"});
  session.dispose();
});

it("dismisses the copied outline only after successful dialog navigation and retains paste data", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.pasteText("source"); session.copySelection();
    const clipboard = session.snapshot().clipboard, document = session.snapshot().workbook;
    const before = session.snapshot();
    expect(executeWorkbookGoToCommand(session, {kind: "goTo", target: "Missing!A1"})).toEqual({ok: false, code: "unknownSheet"});
    expect(session.snapshot()).toBe(before);
    expect(executeWorkbookGoToCommand(session, {kind: "goTo", target: "C5"})).toEqual({ok: true});
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    expect(session.snapshot().clipboard).toBe(clipboard);
    expect(session.snapshot().workbook).toBe(document);
    session.copySelection();
    expect(executeWorkbookGoToCommand(session, {kind: "goToSpecial", specialKind: "lastCell"})).toEqual({ok: true});
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    session.copySelection();
    expect(executeWorkbookGoToCommand(session, {kind: "goToSpecial", specialKind: "currentRegion"})).toEqual({ok: true});
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
  } finally { session.dispose(); }
});

it("preserves a newer copy created by a navigation subscriber", async () => {
  for (const throughNameBox of [false, true]) {
    const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
    try {
      session.copySelection(); let copied = false;
      session.subscribe(() => {
        if (!copied && session.snapshot().selection.activeCell.row === 4) {
          copied = true; session.copySelection();
        }
      });
      if (throughNameBox) expect(await session.commitNameBoxValue("C5")).toEqual({ok: true, mode: "goTo"});
      else expect(executeWorkbookGoToCommand(session, {kind: "goTo", target: "C5"})).toEqual({ok: true});
      expect(copied).toBe(true);
      expect(session.snapshot().clipboardOverlayVisible).toBe(true);
    } finally { session.dispose(); }
  }
});


it("rejects malformed descriptors without changing selection, editing, clipboard or history", () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    session.copySelection(); session.beginEdit("keep draft"); const before = session.snapshot();
    const getter = vi.fn(() => "goTo");
    for (const command of [null, [], {}, {kind: "other"}, {kind: "goTo", target: 123},
      {kind: "goToSpecial", specialKind: "comments"},
      {kind: "goToSpecial", specialKind: "constants", options: null},
      {kind: "goToSpecial", specialKind: "constants", options: []},
      {kind: "goToSpecial", specialKind: "constants", options: {valueTypes: "text"}},
      {kind: "goToSpecial", specialKind: "constants", options: {valueTypes: ["unknown"]}},
      Object.defineProperty({target: "C5"}, "kind", {enumerable: true, get: getter}),
    ]) {
      expect(executeWorkbookGoToCommand(session, command as Parameters<typeof executeWorkbookGoToCommand>[1])).toEqual({ok: false, code: "invalidReference"});
      expect(session.snapshot()).toBe(before);
    }
    expect(getter).not.toHaveBeenCalled();
  } finally { session.dispose(); }
});
it("dispatches the legacy dialog fixture through current named targets, recents and selection", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    expect(getWorkbookGoToReadModel(session.snapshot())).toMatchObject({namedRangeNames: [], recentTargets: []});
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 2, input: "target"}]});
    for (const [name, row, col] of [["Revenue", 1, 1], ["Budget", 2, 2]] as const)
      expect((await session.execute({kind: "name.setRange", name, sheetId, start: {row, col}})).status).toBe("committed");
    expect(getWorkbookGoToReadModel(session.snapshot())).toMatchObject({namedRangeNames: ["Budget", "Revenue"], recentTargets: []});
    session.copySelection();
    expect(executeWorkbookGoToCommand(session, {kind: "goTo", target: "C5"})).toEqual({ok: true});
    expect(session.snapshot().selection).toEqual({activeCell: {row: 4, col: 2}, ranges: [{start: {row: 4, col: 2}, end: {row: 4, col: 2}}]});
    expect(getWorkbookGoToReadModel(session.snapshot()).recentTargets).toEqual(["C5"]);
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    session.selectCell(sheetId, {row: 0, col: 0});
    expect(executeWorkbookGoToCommand(session, {kind: "goToSpecial", specialKind: "lastCell"})).toEqual({ok: true});
    expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 2});
    expect(getWorkbookGoToReadModel(session.snapshot()).recentTargets).toEqual(["C5"]);
  } finally { session.dispose(); }
});
