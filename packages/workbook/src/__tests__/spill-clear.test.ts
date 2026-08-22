import { describe, expect, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { SpreadsheetEngine } from "../SpreadsheetEngine";

function createSpillHarness() {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows: 20,
    cols: 10,
    includeDefaultFormulaFunctionPacks: false,
    formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
  });
  const sheetId = engine.getState().sheetOrder[0]!;
  expect(engine.setCellInput(sheetId, 0, 0, "=SEQUENCE(2,1)")).toEqual({
    ok: true,
  });
  expect(engine.getCellData(sheetId, 0, 0)?.spill).toEqual({
    kind: "anchor",
    width: 1,
    height: 2,
  });
  expect(engine.getCellData(sheetId, 1, 0)?.spill).toEqual({
    kind: "child",
    anchor: { row: 0, col: 0 },
  });
  return { engine, sheetId };
}

describe("spill-aware cell clears", () => {
  it.each([
    ["content", (engine: SpreadsheetEngine, sheetId: string) => (
      engine.clearCells(sheetId, [{ row: 1, col: 0 }])
    )],
    ["all", (engine: SpreadsheetEngine, sheetId: string) => (
      engine.clearRangeBundle(
        sheetId,
        [{ row: 1, col: 0 }],
        [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
        [],
      )
    )],
  ] as const)("rejects a spill-child %s clear without publishing a mutation", (_kind, clear) => {
    const { engine, sheetId } = createSpillHarness();
    const before = engine.createDocumentSnapshot();
    const revisionBefore = engine.getRuntimeRevision();
    const subscriber = vi.fn();
    const unsubscribe = engine.subscribe(subscriber);

    const result = clear(engine, sheetId);
    unsubscribe();

    expect(result).toMatchObject({
      ok: false,
      error: {
        code: "spillChildDestination",
        sheetId,
        coord: { row: 1, col: 0 },
        anchor: { row: 0, col: 0 },
        range: {
          start: { row: 0, col: 0 },
          end: { row: 1, col: 0 },
        },
      },
    });
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revisionBefore);
    expect(subscriber).not.toHaveBeenCalled();
  });

  it("allows clearing the spill anchor and removes its generated projection", () => {
    const { engine, sheetId } = createSpillHarness();
    const revisionBefore = engine.getRuntimeRevision();
    const subscriber = vi.fn();
    const unsubscribe = engine.subscribe(subscriber);

    expect(engine.clearCells(sheetId, [{ row: 0, col: 0 }])).toEqual({ ok: true });
    unsubscribe();

    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 0)).toBeUndefined();
    expect(engine.getRuntimeRevision()).toBe(revisionBefore + 1);
    expect(subscriber).toHaveBeenCalledTimes(1);
  });

  it("allows clearing the complete spill footprint", () => {
    const { engine, sheetId } = createSpillHarness();
    const range = {
      start: { row: 0, col: 0 },
      end: { row: 1, col: 0 },
    };

    expect(engine.clearRangeBundle(
      sheetId,
      [{ row: 0, col: 0 }, { row: 1, col: 0 }],
      [range],
      [],
    )).toEqual({ ok: true });

    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(engine.getCellData(sheetId, 1, 0)).toBeUndefined();
  });
});
