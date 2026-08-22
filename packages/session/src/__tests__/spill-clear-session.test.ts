import { describe, expect, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { SpreadsheetEngine, type CellWriteResult } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";

function createSpillHarness(formatSpill = true) {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: 20,
    cols: 10,
    includeDefaultFormulaFunctionPacks: false,
    formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
  });
  const session = new SpreadsheetSession(engine);
  const sheetId = session.getState().activeSheetId;
  expect(engine.setCellInput(sheetId, 0, 0, "=SEQUENCE(2,1)")).toEqual({
    ok: true,
  });
  if (formatSpill) {
    expect(engine.formatCells(sheetId, [{ row: 0, col: 0 }], { bold: true }))
      .toEqual({ ok: true });
    expect(engine.formatCells(sheetId, [{ row: 1, col: 0 }], { italic: true }))
      .toEqual({ ok: true });
  }
  return { engine, session, sheetId };
}

describe("SpreadsheetSession spill-aware clear commands", () => {
  it.each([
    ["content", (session: SpreadsheetSession): CellWriteResult => (
      session.toolbar.clearSelection()
    )],
    ["all", (session: SpreadsheetSession): CellWriteResult => (
      session.toolbar.clearSelectedAll()
    )],
    ["formatting", (session: SpreadsheetSession): CellWriteResult => (
      session.toolbar.clearSelectedFormatting()
    )],
  ] as const)("rejects Clear %s on a spill child without state leakage", (_kind, clear) => {
    const { engine, session } = createSpillHarness();
    session.selection.setActiveCell({ row: 1, col: 0 });
    const documentBefore = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();
    const undoBefore = [...session.getState().undoStack];
    const redoBefore = [...session.getState().redoStack];
    const subscriber = vi.fn();
    const unsubscribe = engine.subscribe(subscriber);

    const result = clear(session);
    unsubscribe();

    expect(result).toMatchObject({
      ok: false,
      error: {
        code: "spillChildDestination",
        coord: { row: 1, col: 0 },
        anchor: { row: 0, col: 0 },
      },
    });
    expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(subscriber).not.toHaveBeenCalled();
    expect(session.getState().undoStack).toEqual(undoBefore);
    expect(session.getState().redoStack).toEqual(redoBefore);
  });

  it("rejects Clear Formatting on an unformatted spill child before the no-op shortcut", () => {
    const { engine, session } = createSpillHarness(false);
    session.selection.setActiveCell({ row: 1, col: 0 });
    const documentBefore = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();
    const historyBefore = {
      undo: [...session.getState().undoStack],
      redo: [...session.getState().redoStack],
    };
    const subscriber = vi.fn();
    const unsubscribe = engine.subscribe(subscriber);

    const result = session.toolbar.clearSelectedFormatting();
    unsubscribe();

    expect(result).toMatchObject({
      ok: false,
      error: {
        code: "spillChildDestination",
        coord: { row: 1, col: 0 },
        anchor: { row: 0, col: 0 },
      },
    });
    expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(subscriber).not.toHaveBeenCalled();
    expect(session.getState().undoStack).toEqual(historyBefore.undo);
    expect(session.getState().redoStack).toEqual(historyBefore.redo);
  });

  it("allows Clear Content on the spill anchor and restores it through history", () => {
    const { engine, session, sheetId } = createSpillHarness();
    session.selection.setActiveCell({ row: 0, col: 0 });
    const before = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();
    const undoDepth = session.getState().undoStack.length;
    const subscriber = vi.fn();
    const unsubscribe = engine.subscribe(subscriber);

    expect(session.toolbar.clearSelection()).toEqual({ ok: true });
    unsubscribe();

    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("");
    expect(engine.getCellData(sheetId, 0, 0)?.spill).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 0)?.spill).toBeUndefined();
    expect(engine.getRuntimeRevision()).toBe(revisionBefore + 1);
    expect(subscriber).toHaveBeenCalledTimes(1);
    expect(session.getState().undoStack).toHaveLength(undoDepth + 1);
    const after = engine.createDocumentSnapshot();

    session.undo();
    expect(engine.createDocumentSnapshot()).toEqual(before);
    session.redo();
    expect(engine.createDocumentSnapshot()).toEqual(after);
  });

  it("allows Clear All on the complete spill footprint and restores it through history", () => {
    const { engine, session, sheetId } = createSpillHarness();
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    const before = engine.createDocumentSnapshot();
    const undoDepth = session.getState().undoStack.length;

    expect(session.toolbar.clearSelectedAll()).toEqual({ ok: true });

    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 0)).toBeUndefined();
    expect(session.getState().undoStack).toHaveLength(undoDepth + 1);
    const after = engine.createDocumentSnapshot();
    session.undo();
    expect(engine.createDocumentSnapshot()).toEqual(before);
    session.redo();
    expect(engine.createDocumentSnapshot()).toEqual(after);
  });

  it("allows Clear Formatting on the complete spill footprint", () => {
    const { engine, session, sheetId } = createSpillHarness();
    session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
    const undoDepth = session.getState().undoStack.length;

    expect(session.toolbar.clearSelectedFormatting()).toEqual({ ok: true });

    expect(engine.getCellData(sheetId, 0, 0)?.spill?.kind).toBe("anchor");
    expect(engine.getCellData(sheetId, 1, 0)?.spill?.kind).toBe("child");
    expect(engine.getCellData(sheetId, 0, 0)?.format).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 0)?.format).toBeUndefined();
    expect(session.getState().undoStack).toHaveLength(undoDepth + 1);
  });
});
