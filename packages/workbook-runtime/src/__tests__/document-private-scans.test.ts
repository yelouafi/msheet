import {expect, it, vi} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {decodeDocumentSheets} from "../decode-document-sheets";
import {planDocumentFormulaCalculation, planSavedSpillClaims} from "../prepare-document-formula-calculation";
import {createFormulaEnvironment} from "../formula-environment";
import {decodeDocumentFormulaEvaluations} from "../features/document-formula-evaluations";
import {createCommandBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import {readStoredCell, storedCells} from "../internal/cell-store";
import {InitialCalculatedProjection} from "../internal/initial-calculated-projection";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {PackedGraphCodec} from "../internal/packed-graph";
import {ownData} from "../internal/owned-data";
import type {AuthoredCell, CalculatedCell} from "../model/workbook";

function finish<T, Yield, Next>(plan: Generator<Yield, T, Next>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}
const budget = () => createCommandBudget(DEFAULT_CALCULATION_LIMITS);

it("counts comments and inspects saved spill claims without expanding packed cell graphs", () => {
  const runtime = new WorkbookRuntime({rows: 128, cols: 2}, () => {}), captured = runtime.read().state;
  const source = runtime.snapshot().document(), header = source.sheets["sheet-1"];
  const authored = new CellStoreBuilder<AuthoredCell>(new PackedCellCodec()), saved = new CellStoreBuilder<CalculatedCell>(new PackedCellCodec());
  for (let row = 0; row < 64; row++) {
    authored.add(row, 0, {content: {kind: "formula", formula: "=2"}});
    saved.add(row, 0, {value: {kind: "number", value: 2}, ...(row === 31 ? {spill: {kind: "anchor" as const, height: 2, width: 1}} : {})});
  }
  const candidate = ownData({...captured, document: {...captured.document, sheets: {"sheet-1": {...captured.document.sheets["sheet-1"], cells: finish(authored.planFinish())}}},
    calculation: {...captured.calculation, cells: {"sheet-1": finish(saved.planFinish())}}});
  const noExpansion = vi.spyOn(PackedGraphCodec.prototype, "read").mockImplementation(() => {throw Error("Private scalar scan expanded a graph.");});
  try {
    const sheetBudget = budget(), sheetInput = {"sheet-1": {...header, cells: Array.from({length: 64}, (_, row) =>
      ({row, col: 0, data: {content: {kind: "formula", formula: "=2"}}}))}};
    const sheets = decodeDocumentSheets(sheetInput, ["sheet-1"], null, sheetBudget);
    expect(sheets.sheetOrder).toEqual(["sheet-1"]);
    expect(sheetBudget.remaining("maxCellReads")).toBe(DEFAULT_CALCULATION_LIMITS.maxCellReads - 128);
    const evaluations = Array.from({length: 64}, (_, row) => ({row, col: 0, data: {timeZoneOffsetMinutes: 0, time: 1, randomSeed: 2}}));
    const stampBudget = budget(), stamps = decodeDocumentFormulaEvaluations(evaluations, candidate.document.sheets["sheet-1"].cells, {rows: 128, cols: 2}, stampBudget);
    expect([...storedCells(stamps)]).toHaveLength(64);
    expect(stampBudget.remaining("maxCellReads")).toBe(DEFAULT_CALCULATION_LIMITS.maxCellReads - 192);
    expect(() => decodeDocumentFormulaEvaluations(evaluations, candidate.document.sheets["sheet-1"].cells, {rows: 128, cols: 2},
      createCommandBudget({...DEFAULT_CALCULATION_LIMITS, maxCellReads: 128}))).toThrow("maxCellReads");
    expect(readStoredCell(stamps, 63, 0)).toEqual({present: true, value: {timeZoneOffsetMinutes: 0, time: 1, randomSeed: 2}});
    expect(() => decodeDocumentFormulaEvaluations(evaluations.slice(0, 63), candidate.document.sheets["sheet-1"].cells, {rows: 128, cols: 2}, budget())).toThrow("Missing formula evaluation input");
    expect(() => decodeDocumentFormulaEvaluations([...evaluations, {row: 64, col: 0, data: {timeZoneOffsetMinutes: 0, time: 1, randomSeed: 2}}],
      candidate.document.sheets["sheet-1"].cells, {rows: 128, cols: 2}, budget())).toThrow("Orphaned formula evaluation input");
    expect(() => decodeDocumentFormulaEvaluations([...evaluations, {row: 64, col: 0, data: {timeZoneOffsetMinutes: 0, time: 1, randomSeed: NaN}}],
      candidate.document.sheets["sheet-1"].cells, {rows: 128, cols: 2}, budget())).toThrow("Invalid");
    const claimBudget = budget(), claims = finish(planSavedSpillClaims(candidate, DEFAULT_CALCULATION_LIMITS, claimBudget));
    expect(claimBudget.remaining("maxCellReads")).toBe(DEFAULT_CALCULATION_LIMITS.maxCellReads - 64);
    expect(claims.droppedClaimCells).toBe(0);
    expect([...storedCells(claims.claims["sheet-1"])]).toEqual([[31, 0, {height: 2, width: 1}]]);
  } finally {noExpansion.mockRestore(); runtime.dispose();}
});

it("avoids observed graph reads during private formula replay and stable spill metadata preparation", async () => {
  const runtime = new WorkbookRuntime({rows: 64, cols: 2}, error => {throw error;});
  let plan: ReturnType<typeof planDocumentFormulaCalculation> | undefined;
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes:
      Array.from({length: 64}, (_, row) => [{row, col: 0, input: `=${row}`}, {row, col: 1, input: `=A${row + 1}+1`}]).flat(),
    })).status).toBe("committed");
    const captured = runtime.read().state, originalFinish = InitialCalculatedProjection.prototype.planFinishCells, originalRead = PackedGraphCodec.prototype.read;
    let metadata = false;
    vi.spyOn(InitialCalculatedProjection.prototype, "planFinishCells").mockImplementation(function (this: InitialCalculatedProjection) {
      const cell = this.read(0, 1), calculated = cell.present && cell.value !== null && typeof cell.value === "object" && Object.hasOwn(cell.value, "value");
      const finishing = originalFinish.call(this);
      return (function* () {const cells = yield* finishing; if (calculated) metadata = true; return cells;})();
    });
    vi.spyOn(PackedGraphCodec.prototype, "read").mockImplementation(function (this: PackedGraphCodec<unknown>, pack, slot, remember = true) {
      if (remember) throw Error("Private formula reconstruction populated an observed graph cache.");
      return originalRead.call(this, pack, slot, remember);
    });
    plan = planDocumentFormulaCalculation(captured, createFormulaEnvironment([]), DEFAULT_CALCULATION_LIMITS, budget(), captured.calculation.formulaEvaluations);
    const result = finish(plan);
    expect(metadata).toBe(true); expect(result.status).toBe("prepared");
    vi.restoreAllMocks();
    if (result.status !== "prepared") throw Error(`Unexpected ${result.status}`);
    expect(readStoredCell(result.state.calculation.cells["sheet-1"], 63, 1)).toEqual({present: true, value: {value: {kind: "number", value: 64}}});
    expect(runtime.read().state).toBe(captured);
  } finally {plan?.return(undefined as never); vi.restoreAllMocks(); runtime.dispose();}
});
