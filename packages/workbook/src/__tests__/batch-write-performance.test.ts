import { describe, expect, it, vi } from "vitest";
import { SpreadsheetEngine } from "../SpreadsheetEngine";

describe("batch cell-write parsing", () => {
  it("parses repeated unformatted inputs once per large transaction", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    const parseSpy = vi.spyOn(
      engine as unknown as { parseCellInput(input: string): unknown },
      "parseCellInput",
    );

    expect(engine.writeCells(Array.from({ length: 128 }, (_, row) => ({
      kind: "input" as const,
      sheetId,
      row,
      col: 0,
      input: "25%",
    })), { formulaPlan: "rebuild" })).toEqual({ ok: true });

    expect(parseSpy).toHaveBeenCalledTimes(1);
    const first = engine.getState().sheets[sheetId]!.cells["0,0"]!;
    const second = engine.getState().sheets[sheetId]!.cells["1,0"]!;
    expect(first).not.toBe(second);
    expect(first.source).not.toBe(second.source);
    expect(first.format).not.toBe(second.format);
    expect(first).toMatchObject({
      input: "25%",
      source: { kind: "number", isPercent: true },
      value: { kind: "number", value: 0.25 },
    });
  });

  it("keeps user and canonical formula parsing in separate cache lanes", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    const parseSpy = vi.spyOn(
      engine as unknown as { parseCellInput(input: string): unknown },
      "parseCellInput",
    );

    expect(engine.writeCells(Array.from({ length: 64 }, (_, row) => ({
      kind: "input" as const,
      sheetId,
      row,
      col: 0,
      input: "=1+2",
      formulaMode: row % 2 === 0 ? "user" as const : "canonical" as const,
    })), { formulaPlan: "rebuild" })).toEqual({ ok: true });

    expect(parseSpy).toHaveBeenCalledTimes(2);
    expect(engine.getCellData(sheetId, 0, 0)?.value)
      .toMatchObject({ kind: "number", value: 3 });
    expect(engine.getCellData(sheetId, 1, 0)?.value)
      .toMatchObject({ kind: "number", value: 3 });
  });

  it("removes unformatted cells and rebuilds formulas once for a large clear", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    const coords = Array.from({ length: 128 }, (_, row) => ({ row, col: 0 }));
    engine.writeCells(coords.map(({ row, col }) => ({
      kind: "input" as const,
      sheetId,
      row,
      col,
      input: "Repeated value",
    })), { formulaPlan: "rebuild" });
    const formulaSyncSpy = vi.spyOn(
      engine as unknown as {
        syncFormulaPlanCell(
          document: unknown,
          targetSheetId: string,
          key: string,
        ): void;
      },
      "syncFormulaPlanCell",
    );
    let notifications = 0;
    engine.subscribe(() => {
      notifications += 1;
    });

    expect(engine.clearCells(sheetId, coords)).toEqual({ ok: true });

    expect(Object.keys(engine.getState().sheets[sheetId]!.cells)).toHaveLength(0);
    expect(formulaSyncSpy).not.toHaveBeenCalled();
    expect(notifications).toBe(1);
  });

  it("retains formatting while clearing stored input", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.writeCells([{
      kind: "input",
      sheetId,
      row: 0,
      col: 0,
      input: "Value",
      format: { bold: true },
    }]);

    expect(engine.clearCells(sheetId, [{ row: 0, col: 0 }]))
      .toEqual({ ok: true });
    expect(engine.getState().sheets[sheetId]!.cells["0,0"]).toEqual({
      input: "",
      value: null,
      format: { bold: true },
    });
  });
});
