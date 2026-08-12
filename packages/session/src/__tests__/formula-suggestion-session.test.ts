import { describe, expect, it } from "vitest";
import { SpreadsheetEngine, type PersistedState } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createHarness(options: {
  functionLanguage?: "" | "en" | "fr";
  locale?: string;
  persistedState?: PersistedState;
} = {}) {
  const engine = new SpreadsheetEngine({
    persistence: options.persistedState
      ? { load: () => options.persistedState ?? null, save: () => {} }
      : null,
    rows: 20,
    cols: 10,
    locale: options.locale,
    functionLanguage: options.functionLanguage,
  });
  const session = new SpreadsheetSession(engine);
  return { engine, session };
}

function activeSheetId(session: SpreadsheetSession): string {
  return session.getState().activeSheetId;
}

describe("SpreadsheetSession formula suggestions", () => {
  it("infers the adjacent column without crossing nonnumeric cells", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "Heading");
    engine.setCellInput(sheetId, 1, 0, "10");
    engine.setCellInput(sheetId, 2, 0, "20");
    session.selection.setActiveCell({ row: 3, col: 0 });

    expect(session.formulaSuggestions.getSuggestion("sum")).toEqual({
      command: { kind: "startFormulaSuggestion", function: "sum" },
      direction: "column",
      enabled: true,
      formula: "=SUM(A2:A3)",
      function: "sum",
      sourceRange: {
        start: { row: 1, col: 0 },
        end: { row: 2, col: 0 },
      },
      target: { row: 3, col: 0 },
    });
  });

  it("chooses the longer row run, prefers the column on ties, and never includes the target", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 1, 3, "100");
    engine.setCellInput(sheetId, 2, 1, "3");
    engine.setCellInput(sheetId, 2, 2, "4");
    session.selection.setActiveCell({ row: 2, col: 3 });

    expect(session.formulaSuggestions.getSuggestion("average")).toMatchObject({
      direction: "row",
      formula: "=AVERAGE(B3:C3)",
      sourceRange: {
        start: { row: 2, col: 1 },
        end: { row: 2, col: 2 },
      },
      target: { row: 2, col: 3 },
    });

    engine.setCellInput(sheetId, 1, 2, "50");
    session.selection.setActiveCell({ row: 2, col: 2 });
    expect(session.formulaSuggestions.getSuggestion("max")).toMatchObject({
      direction: "column",
      formula: "=MAX(C2)",
    });
  });

  it("offers editable empty-argument formulas when no safe range exists", () => {
    const { session } = createHarness();

    expect(session.formulaSuggestions.getReadModel().options.map((option) => option.formula))
      .toEqual([
        "=SUM()",
        "=AVERAGE()",
        "=COUNT()",
        "=MIN()",
        "=MAX()",
      ]);
  });

  it("localizes suggested function names while keeping the committed formula canonical", () => {
    const { engine, session } = createHarness({
      functionLanguage: "fr",
      locale: "fr-FR",
    });
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "20");
    session.selection.setActiveCell({ row: 2, col: 0 });

    const suggestion = session.formulaSuggestions.getSuggestion("average");
    expect(suggestion.formula).toBe("=MOYENNE(A1:A2)");
    expect(session.formulaSuggestions.execute(suggestion.command)).toBe(true);
    expect(session.getState().editValue).toBe("=MOYENNE(A1:A2)");
    expect(session.editor.commitEdit()).toBe(true);
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("=AVERAGE(A1:A2)");
  });

  it("previews without persistence writes, commits once, and round-trips through history and persistence", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "10");
    engine.setCellInput(sheetId, 1, 0, "20");
    session.selection.setActiveCell({ row: 2, col: 0 });
    const selection = session.getState().selection;
    session.clipboard.copy();

    const command = session.formulaSuggestions.getSuggestion("sum").command;
    expect(JSON.parse(JSON.stringify(command))).toEqual(command);
    expect(session.formulaSuggestions.dispatch(command)).toBe(true);
    expect(session.getState()).toMatchObject({
      editingCell: { row: 2, col: 0 },
      editValue: "=SUM(A1:A2)",
      selection,
      clipboardOverlayVisible: false,
    });
    expect(engine.createPersistedState().sheets[sheetId]?.cells["2,0"]).toBeUndefined();
    expect(session.formulaSuggestions.dispatch(command)).toBe(false);

    session.editor.setEditValue("=AVERAGE(A1:A2)");
    expect(session.editor.commitEdit()).toBe(true);
    expect(engine.getCellData(sheetId, 2, 0)).toMatchObject({
      input: "=AVERAGE(A1:A2)",
      value: { kind: "number", value: 15 },
    });

    session.undo();
    expect(engine.getCellData(sheetId, 2, 0)).toBeUndefined();
    session.redo();
    expect(engine.getCellData(sheetId, 2, 0)?.input).toBe("=AVERAGE(A1:A2)");

    const persistedState = engine.createPersistedState();
    const reopened = createHarness({ persistedState });
    const reopenedSheetId = activeSheetId(reopened.session);
    expect(reopened.engine.getCellData(reopenedSheetId, 2, 0)).toMatchObject({
      input: "=AVERAGE(A1:A2)",
      value: { kind: "number", value: 15 },
    });
  });

  it("cancels a preview without changing the active selection or history", () => {
    const { engine, session } = createHarness();
    const sheetId = activeSheetId(session);
    engine.setCellInput(sheetId, 0, 0, "8");
    session.selection.setActiveCell({ row: 1, col: 0 });
    const selection = session.getState().selection;
    const historyLength = session.getState().undoStack.length;

    expect(session.formulaSuggestions.execute({
      kind: "startFormulaSuggestion",
      function: "count",
    })).toBe(true);
    session.editor.cancelEdit();

    expect(session.getState().selection).toBe(selection);
    expect(session.getState().undoStack).toHaveLength(historyLength);
    expect(engine.getCellData(sheetId, 1, 0)).toBeUndefined();
  });
});
