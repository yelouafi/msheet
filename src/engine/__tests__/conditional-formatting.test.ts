import { describe, expect, it } from "vitest";
import {
  SpreadsheetEngine,
  type PersistedState,
  type PersistenceAdapter,
} from "../SpreadsheetEngine";
import { SpreadsheetSession } from "../SpreadsheetSession";
import { getEffectiveCellFormat } from "../conditional-formatting";

function createHarness(options: ConstructorParameters<typeof SpreadsheetEngine>[0] = {}) {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: 20,
    cols: 10,
    ...options,
  });
  const session = new SpreadsheetSession(engine);
  return { engine, session };
}

function activeSheetId(session: SpreadsheetSession) {
  return session.getState().activeSheetId;
}

function effectiveFormat(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
  row: number,
  col: number,
) {
  const sheet = engine.getState().sheets[activeSheetId(session)];
  return getEffectiveCellFormat(
    sheet,
    { row, col },
    engine.getCellData(activeSheetId(session), row, col)?.format,
  );
}

describe("conditional formatting", () => {
  it("applies greater-than formatting without changing stored cell formatting", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "4");
    engine.setCellInput(sheetId, 1, 0, "8");
    engine.formatCells(sheetId, [{ row: 1, col: 0 }], { bold: true });
    session.setSelection({ row: 0, col: 0 }, { row: 1, col: 0 });

    const added = session.addGreaterThanConditionalFormatRule(5, {
      bgColor: "#fce8e6",
      textColor: "#a50e0e",
    });

    expect(added).toBe(true);
    expect(engine.getCellData(sheetId, 1, 0)?.format).toEqual({ bold: true });
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 1, 0)).toMatchObject({
      bold: true,
      bgColor: "#fce8e6",
      textColor: "#a50e0e",
    });
  });

  it("keeps conditional formatting history-aware", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "9");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.addGreaterThanConditionalFormatRule(5, { bgColor: "#fce8e6" });

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
    session.undo();
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    session.redo();
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
  });

  it("updates, deletes, and reorders rules with history", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "9");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.addGreaterThanConditionalFormatRule(5, { bgColor: "#fce8e6" });
    const firstRuleId = engine.getState().sheets[sheetId].conditionalFormats?.[0]?.id;
    session.addGreaterThanConditionalFormatRule(3, { bgColor: "#d7f4df" });
    const secondRuleId = engine.getState().sheets[sheetId].conditionalFormats?.[0]?.id;

    if (!firstRuleId || !secondRuleId) throw new Error("Expected rule ids");
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#d7f4df");

    expect(session.moveConditionalFormatRule(secondRuleId, "down")).toBe(true);
    expect(engine.getState().sheets[sheetId].conditionalFormats?.map((rule) => rule.id)).toEqual([
      firstRuleId,
      secondRuleId,
    ]);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");

    expect(session.updateGreaterThanConditionalFormatRule(firstRuleId, 10, {
      bgColor: "#fff4cc",
    })).toBe(true);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#d7f4df");

    session.undo();
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#fce8e6");
    session.redo();
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#d7f4df");

    expect(session.deleteConditionalFormatRule(secondRuleId)).toBe(true);
    expect(engine.getState().sheets[sheetId].conditionalFormats?.map((rule) => rule.id)).toEqual([
      firstRuleId,
    ]);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();

    session.undo();
    expect(engine.getState().sheets[sheetId].conditionalFormats?.map((rule) => rule.id)).toEqual([
      firstRuleId,
      secondRuleId,
    ]);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#d7f4df");
  });

  it("adds and updates rules with explicit apply ranges", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "9");
    engine.setCellInput(sheetId, 0, 1, "9");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });

    expect(session.addGreaterThanConditionalFormatRule(
      5,
      { bgColor: "#fce8e6" },
      [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
    )).toBe(true);
    const ruleId = engine.getState().sheets[sheetId].conditionalFormats?.[0]?.id;
    if (!ruleId) throw new Error("Expected rule id");

    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 0, 1)?.bgColor).toBe("#fce8e6");

    expect(session.updateGreaterThanConditionalFormatRule(
      ruleId,
      5,
      { bgColor: "#d7f4df" },
      [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
    )).toBe(true);
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBe("#d7f4df");
    expect(effectiveFormat(engine, session, 0, 1)?.bgColor).toBeUndefined();
    expect(engine.getState().sheets[sheetId].conditionalFormats?.[0]?.ranges).toEqual([
      { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
    ]);

    session.undo();
    expect(effectiveFormat(engine, session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(engine, session, 0, 1)?.bgColor).toBe("#fce8e6");
  });

  it("rejects conditional format ranges outside the grid", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);

    expect(session.addGreaterThanConditionalFormatRule(
      5,
      { bgColor: "#fce8e6" },
      [{ start: { row: -1, col: 0 }, end: { row: 0, col: 0 } }],
    )).toBe(false);
    expect(engine.getState().sheets[sheetId].conditionalFormats ?? []).toEqual([]);
  });

  it("persists and restores conditional formatting rules", () => {
    let saved: PersistedState | undefined;
    const persistence: PersistenceAdapter = {
      load: () => saved ?? null,
      save: (state) => {
        saved = JSON.parse(JSON.stringify(state)) as PersistedState;
      },
    };
    const { engine, session } = createHarness({ persistence });
    const sheetId = activeSheetId(session);

    engine.setCellInput(sheetId, 0, 0, "7");
    session.setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    session.addGreaterThanConditionalFormatRule(5, { bgColor: "#fce8e6" });

    if (!saved) throw new Error("Expected conditional formatting state to be persisted");
    const savedState = saved;
    expect(savedState.sheets[sheetId].conditionalFormats).toHaveLength(1);

    const restoredEngine = new SpreadsheetEngine({
      persistence,
      rows: 20,
      cols: 10,
    });
    const restoredSession = new SpreadsheetSession(restoredEngine);

    expect(effectiveFormat(restoredEngine, restoredSession, 0, 0)?.bgColor).toBe("#fce8e6");
  });
});
