import { describe, expect, it } from "vitest";
import { getPreparedCellInput, SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../SpreadsheetSession";
import {
  PREPARED_TEXT_PASTE_CELL_KIND,
  prepareTextPaste,
  type PreparedTextPaste,
  type TextPastePreparationExecutor,
  type TextPasteSettings,
} from "../text-paste";

const SETTINGS = {
  dateOrderPreference: "mdy" as const,
  decimalSeparator: ".",
  functionLanguage: "en" as const,
  locale: "en-US",
  thousandsSeparator: ",",
} satisfies TextPasteSettings;

describe("worker-prepared text paste", () => {
  it("classifies quoted text, numbers, booleans, formulas, and dates", () => {
    const prepared = prepareTextPaste({
      settings: SETTINGS,
      text: "hello\t25%\tTRUE\t=SUM(A1:C1)\n\"line\ncontent\"\t1/2/2024",
    });

    expect([...prepared.rowLengths]).toEqual([4, 2]);
    expect(prepared.columnCount).toBe(4);
    expect([...prepared.kinds]).toEqual([
      PREPARED_TEXT_PASTE_CELL_KIND.text,
      PREPARED_TEXT_PASTE_CELL_KIND.number,
      PREPARED_TEXT_PASTE_CELL_KIND.boolean,
      PREPARED_TEXT_PASTE_CELL_KIND.formula,
      PREPARED_TEXT_PASTE_CELL_KIND.text,
      PREPARED_TEXT_PASTE_CELL_KIND.temporal,
    ]);
    expect(getPreparedCellInput(prepared, 4)).toBe("line\ncontent");
    expect(prepared.numericValues[1]).toBe(0.25);
    expect(prepared.sourceFlags[1]).toBe(1);
    expect(prepared.sourceFlags[2]).toBe(1);
    expect(prepared.temporalKinds[5]).toBe(1);
  });

  it("dictionary-encodes repeated inputs for cheap worker delivery", () => {
    const prepared = prepareTextPaste({
      settings: SETTINGS,
      text: "North\tNorth\t25%\nNorth\t25%\t",
    });

    expect(prepared.inputDictionary).toEqual(["", "North", "25%"]);
    expect([...prepared.inputIndexes]).toEqual([1, 1, 2, 1, 2, 0]);
    expect(Array.from({ length: prepared.kinds.length }, (_, index) => (
      getPreparedCellInput(prepared, index)
    ))).toEqual(["North", "North", "25%", "North", "25%", ""]);
  });

  it("keeps staged async paste atomic and records one undoable range", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    let resolvePreparation!: (prepared: PreparedTextPaste) => void;
    const executor: TextPastePreparationExecutor = {
      prepare: () => new Promise((resolve) => {
        resolvePreparation = resolve;
      }),
    };
    let yieldCount = 0;
    const session = new SpreadsheetSession(engine, {
      textPasteCommitScheduler: {
        chunkSize: 1,
        yieldToHost: () => {
          yieldCount += 1;
          expect(engine.getState().sheets[sheetId]!.cells).toEqual({});
          return Promise.resolve();
        },
      },
      textPastePreparationExecutor: executor,
    });

    const pendingPaste = session.clipboard.pasteTextAsync("A\tB\tC");
    expect(engine.getState().sheets[sheetId]!.cells).toEqual({});
    resolvePreparation(prepareTextPaste({ settings: SETTINGS, text: "A\tB\tC" }));

    expect(await pendingPaste).toEqual({ ok: true });
    expect(yieldCount).toBe(2);
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("A");
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("C");
    expect(session.getState().undoStack.slice(-1)[0]?.kind).toBe("cellRange");

    session.undo();
    expect(engine.getState().sheets[sheetId]!.cells).toEqual({});
    session.redo();
    expect(engine.getCellData(sheetId, 0, 2)?.input).toBe("C");
  });

  it("keeps the destination captured when asynchronous preparation starts", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    let resolvePreparation!: (prepared: PreparedTextPaste) => void;
    const session = new SpreadsheetSession(engine, {
      textPastePreparationExecutor: {
        prepare: () => new Promise((resolve) => {
          resolvePreparation = resolve;
        }),
      },
    });

    const pendingPaste = session.clipboard.pasteTextAsync("A\tB");
    session.selection.setActiveCell({ row: 5, col: 5 });
    resolvePreparation(prepareTextPaste({ settings: SETTINGS, text: "A\tB" }));

    await expect(pendingPaste).resolves.toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("A");
    expect(engine.getCellData(sheetId, 0, 1)?.input).toBe("B");
    expect(engine.getCellData(sheetId, 5, 5)).toBeUndefined();
  });

  it("cancels an asynchronous paste after the active sheet changes", async () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const originalSheetId = engine.getState().sheetOrder[0]!;
    let resolvePreparation!: (prepared: PreparedTextPaste) => void;
    const session = new SpreadsheetSession(engine, {
      textPastePreparationExecutor: {
        prepare: () => new Promise((resolve) => {
          resolvePreparation = resolve;
        }),
      },
    });

    const pendingPaste = session.clipboard.pasteTextAsync("A");
    const nextSheetId = session.sheets.addSheet();
    resolvePreparation(prepareTextPaste({ settings: SETTINGS, text: "A" }));

    await expect(pendingPaste).resolves.toEqual({ cancelled: true, ok: true });
    expect(engine.getCellData(originalSheetId, 0, 0)).toBeUndefined();
    expect(engine.getCellData(nextSheetId, 0, 0)).toBeUndefined();
  });
});
