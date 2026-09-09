import { describe, expect, it } from "vitest";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createHarness() {
  const engine = new SpreadsheetEngine({ persistence: null, rows: 20, cols: 10 });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  return { engine, session, sheetId };
}

describe("hyperlink session", () => {
  it("keeps an explicit foreign worksheet name available in the legacy hyperlink editor", () => {
    const {engine, session, sheetId} = createHarness();
    const other = engine.addSheet(), scope = {kind: "worksheet" as const, sheetId: other};
    engine.defineNamedRange("Foreign", {sheetId: other, start: {row: 1, col: 1}, scope});
    expect(engine.setCellHyperlink(sheetId, 0, 0, {kind: "namedRange", name: "Foreign", scope})).toBe(true);
    const model = session.hyperlinks.getAuthoringReadModel({tooltip: "Go"});
    expect(model.namedRangeNames).toContain("Foreign");
    expect(session.hyperlinks.dispatch(model.command)).toMatchObject({ok: true});
    expect(session.hyperlinks.execute({kind: "activateHyperlink", sheetId, row: 0, col: 0})).toMatchObject({ok: true});
    expect(session.getState()).toMatchObject({activeSheetId: other, selection: {activeCell: {row: 1, col: 1}}});
  });
  it("preserves explicit hyperlink scope during legacy authoring and activation", () => {
    const {engine, session, sheetId} = createHarness();
    engine.defineNamedRange("Place", {sheetId, start: {row: 1, col: 2}});
    engine.defineNamedRange("Place", {sheetId, start: {row: 3, col: 4}, scope: {kind: "worksheet", sheetId}});
    engine.setCellInput(sheetId, 0, 0, "Go");
    const scope = {kind: "workbook" as const};
    expect(engine.setCellHyperlink(sheetId, 0, 0, {kind: "namedRange", name: "Place", scope})).toBe(true);
    expect(engine.getCellData(sheetId, 0, 0)?.hyperlink).toMatchObject({scope});
    expect(session.hyperlinks.dispatch(session.hyperlinks.getAuthoringReadModel({tooltip: "Updated"}).command)).toMatchObject({ok: true});
    expect(engine.getCellData(sheetId, 0, 0)?.hyperlink).toMatchObject({scope, tooltip: "Updated"});
    expect(session.hyperlinks.execute({kind: "activateHyperlink", sheetId, row: 0, col: 0})).toMatchObject({ok: true});
    expect(session.getState().selection.activeCell).toEqual({row: 1, col: 2});
  });
  it("normalizes bare host ports and rejects malformed or unsafe URL targets", () => {
    const { session } = createHarness();
    const valid = session.hyperlinks.getAuthoringReadModel({
      displayText: "Local service",
      targetKind: "url",
      targetText: "example.com:8080/path",
    });
    expect(valid.command).toMatchObject({
      target: { kind: "url", url: "example.com:8080/path" },
    });
    expect(session.hyperlinks.dispatch(valid.command)).toEqual({
      ok: true,
      mode: "created",
    });
    expect(session.hyperlinks.getAuthoringReadModel().draft.targetText)
      .toBe("https://example.com:8080/path");

    session.hyperlinks.dispatch(
      session.hyperlinks.getAuthoringReadModel().removeCommand,
    );
    expect(session.hyperlinks.getAuthoringReadModel({
      targetKind: "url",
      targetText: "https://%",
    })).toMatchObject({ command: null, errorCode: "invalidUrl" });
    expect(session.hyperlinks.getAuthoringReadModel({
      targetKind: "url",
      targetText: "javascript:alert(1)",
    })).toMatchObject({ command: null, errorCode: "unsafeProtocol" });
  });

  it("authors distinct display text and targets with one history entry per change", () => {
    const { engine, session, sheetId } = createHarness();
    const createModel = session.hyperlinks.getAuthoringReadModel({
      displayText: "Docs",
      targetKind: "url",
      targetText: "example.com/guide",
      tooltip: "Open the guide",
    });

    expect(session.hyperlinks.dispatch(createModel.command)).toEqual({
      ok: true,
      mode: "created",
    });
    expect(engine.getCellData(sheetId, 0, 0)).toMatchObject({
      input: "Docs",
      hyperlink: {
        kind: "external",
        target: "https://example.com/guide",
        display: "Docs",
        tooltip: "Open the guide",
      },
    });
    expect(session.getState().undoStack).toHaveLength(1);

    const updateModel = session.hyperlinks.getAuthoringReadModel({
      displayText: "Email support",
      targetKind: "email",
      targetText: "help@example.com",
      tooltip: "",
    });
    expect(session.hyperlinks.dispatch(updateModel.command)).toEqual({
      ok: true,
      mode: "updated",
    });
    expect(session.getState().undoStack).toHaveLength(2);
    expect(engine.getCellData(sheetId, 0, 0)?.hyperlink).toMatchObject({
      kind: "external",
      target: "mailto:help@example.com",
    });

    session.undo();
    expect(engine.getCellData(sheetId, 0, 0)?.hyperlink).toMatchObject({
      target: "https://example.com/guide",
    });
    session.redo();
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("Email support");

    const removeCommand = session.hyperlinks.getAuthoringReadModel().removeCommand;
    expect(session.hyperlinks.dispatch(removeCommand)).toEqual({ ok: true, mode: "removed" });
    expect(engine.getCellData(sheetId, 0, 0)?.hyperlink).toBeUndefined();
  });

  it("navigates range and named-range links internally", () => {
    const { engine, session, sheetId } = createHarness();
    const targetSheetId = engine.addSheet();
    engine.renameSheet(targetSheetId, "Targets");

    let sheetModel = session.hyperlinks.getAuthoringReadModel({
      displayText: "Targets sheet",
      targetKind: "sheet",
      sheetId: targetSheetId,
      targetText: "",
    });
    expect(session.hyperlinks.dispatch(sheetModel.command).ok).toBe(true);
    expect(engine.getCellData(sheetId, 0, 0)?.hyperlink).toMatchObject({
      kind: "range",
      sheetId: targetSheetId,
      range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
    });
    expect(session.hyperlinks.dispatch(
      session.hyperlinks.getAuthoringReadModel().activateCommand,
    ).ok).toBe(true);
    expect(session.getState()).toMatchObject({
      activeSheetId: targetSheetId,
      selection: { activeCell: { row: 0, col: 0 } },
    });

    session.sheets.setActiveSheet(sheetId);
    session.selection.setActiveCell({ row: 1, col: 0 });

    let model = session.hyperlinks.getAuthoringReadModel({
      displayText: "Jump",
      targetKind: "range",
      sheetId: targetSheetId,
      targetText: "B2:C3",
    });
    expect(session.hyperlinks.dispatch(model.command).ok).toBe(true);
    expect(session.hyperlinks.dispatch(
      session.hyperlinks.getAuthoringReadModel().activateCommand,
    )).toEqual({
      ok: true,
      mode: "navigated",
    });
    expect(session.getState()).toMatchObject({
      activeSheetId: targetSheetId,
      selection: { activeCell: { row: 1, col: 1 } },
    });

    expect(session.namedRanges.dispatch({
      kind: "createNamedRange",
      name: "Landing",
      reference: "='Targets'!$D$4",
      scope: { kind: "workbook" },
    }).ok).toBe(true);
    session.sheets.setActiveSheet(sheetId);
    session.selection.setActiveCell({ row: 1, col: 0 });
    model = session.hyperlinks.getAuthoringReadModel({
      displayText: "Named jump",
      targetKind: "namedRange",
      targetText: "Landing",
    });
    expect(session.hyperlinks.dispatch(model.command).ok).toBe(true);
    expect(session.hyperlinks.dispatch(
      session.hyperlinks.getAuthoringReadModel().activateCommand,
    )).toMatchObject({
      ok: true,
      mode: "navigated",
    });
    expect(session.getState()).toMatchObject({
      activeSheetId: targetSheetId,
      selection: { activeCell: { row: 3, col: 3 } },
    });
  });

  it("queues safe external activation and blocks unsafe imported protocols", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "external",
      target: "https://example.com",
      location: "section",
    });
    expect(session.hyperlinks.execute({
      kind: "activateHyperlink",
      sheetId,
      row: 0,
      col: 0,
    })).toEqual({ ok: true, mode: "externalRequested" });
    expect(session.hyperlinks.takeHostEvent()).toMatchObject({
      kind: "external",
      url: "https://example.com#section",
    });

    engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "external",
      target: "javascript:alert(1)",
    });
    expect(session.hyperlinks.execute({
      kind: "activateHyperlink",
      sheetId,
      row: 0,
      col: 0,
    })).toEqual({ ok: false, code: "unsafeProtocol" });
    expect(session.hyperlinks.takeHostEvent()).toMatchObject({
      kind: "blocked",
      code: "unsafeProtocol",
    });
  });

  it("preserves links for ordinary copy/paste and omits them from paste-special modes", () => {
    const { engine, session, sheetId } = createHarness();
    engine.setCellInput(sheetId, 0, 0, "Source");
    engine.setCellHyperlink(sheetId, 0, 0, {
      kind: "external",
      target: "https://source.example",
    });
    session.selection.setActiveCell({ row: 0, col: 0 });
    session.clipboard.copy();
    session.selection.setActiveCell({ row: 1, col: 0 });
    expect(session.clipboard.paste().ok).toBe(true);
    expect(engine.getCellData(sheetId, 1, 0)?.hyperlink).toMatchObject({
      target: "https://source.example",
    });

    (["values", "formula", "validation", "formats"] as const).forEach((mode, index) => {
      const row = index + 2;
      engine.setCellInput(sheetId, row, 0, "Destination");
      engine.setCellHyperlink(sheetId, row, 0, {
        kind: "external",
        target: `https://destination-${mode}.example`,
      });
      session.selection.setActiveCell({ row, col: 0 });
      expect(session.clipboard.pasteSpecial(mode).ok).toBe(true);
      expect(engine.getCellData(sheetId, row, 0)?.hyperlink).toMatchObject({
        target: `https://destination-${mode}.example`,
      });
    });

    engine.setCellInput(sheetId, 7, 0, "Move me");
    engine.setCellHyperlink(sheetId, 7, 0, {
      kind: "external",
      target: "https://move.example",
    });
    session.selection.setActiveCell({ row: 7, col: 0 });
    session.clipboard.cut();
    session.selection.setActiveCell({ row: 8, col: 0 });
    expect(session.clipboard.paste().ok).toBe(true);
    expect(engine.getCellData(sheetId, 7, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 8, 0)?.hyperlink).toMatchObject({
      target: "https://move.example",
    });
  });
});
