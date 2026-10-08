import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
import {WorkbookRuntime as RuntimeImplementation} from "../WorkbookRuntime";
import {readStoredCell, type CellStore} from "../internal/cell-store";
const sheetId = "sheet-1";

import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";

import {ErrorType, isError} from "@msheet/core/errors";
import {coerceToNumeric} from "@msheet/formula/coercion";
import type {FormulaFunctionDefinition} from "@msheet/formula/function-definition";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";

const TEST_DOUBLEUP_FUNCTION: FormulaFunctionDefinition = {
  id: "doubleup",
  canonicalName: "DOUBLEUP",
  category: "test",
  parameters: [{ kind: "numeric" }],
  signature: {
    parameters: [{ id: "value" }],
  },
  impl(args, ctx, evaluate) {
    const valueNode = args[0];
    if (!valueNode) return ctx.numeric.fromNumber(0);

    const value = evaluate(valueNode, ctx);
    if (isError(value)) return value;

    const numericValue = coerceToNumeric(value, ctx.numeric);
    if (isError(numericValue)) return numericValue;

    return ctx.numeric.mul(numericValue, ctx.numeric.fromNumber(2));
  },
};

const TEST_DOUBLEUP_FUNCTION_PACK: FormulaFunctionPack = {
  name: "test-doubleup",
  functions: [TEST_DOUBLEUP_FUNCTION],
};

  it("recalculates dependent formulas when source cells change", async () => {
    const f = fixture();
    try {

    await f.write(0, 0, "10");
    await f.write(0, 1, "20");
    await f.write(0, 2, "=A1+B1");

    expect(f.value(0, 2)).toBe(30);

    await f.write(0, 0, "5");

    expect(f.value(0, 2)).toBe(25);
    } finally {f.runtime.dispose();}
  });

it("preserves unrelated formula cells during dirty-root recalculation", async () => {
  const runtime = new RuntimeImplementation({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  const write = async (row: number, col: number, input: string) => {
    const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    expect(result.status).toBe("committed");
    return result;
  };
  try {
    await write(0, 0, "10");
    await write(0, 1, "=A1*2");
    await write(0, 3, "40");
    await write(0, 4, "=D1+1");
    const before = runtime.read().state;
    const unrelatedFormulaCell = requiredCell(before.calculation.cells[sheetId], 0, 4);
    const unrelatedAuthoredCell = requiredCell(before.document.sheets[sheetId].cells, 0, 4);
    expect(unrelatedFormulaCell).toBeDefined();
    expect(unrelatedAuthoredCell).toBeDefined();
    const publicCell = runtime.snapshot().cell(sheetId, {row: 0, col: 4});
    const changed = await write(0, 0, "12");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 24});
    // Public reads project authored + calculated records into fresh plain data.
    // Preserve the original identity invariant on both canonical cell records.
    const after = runtime.read().state;
    expect(requiredCell(after.calculation.cells[sheetId], 0, 4)).toBe(unrelatedFormulaCell);
    expect(requiredCell(after.document.sheets[sheetId].cells, 0, 4)).toBe(unrelatedAuthoredCell);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})).toEqual(publicCell);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.value).toEqual({kind: "number", value: 41});
    if (changed.status !== "committed") throw new Error("Expected source edit");
    const document = runtime.snapshot().document();
    await runtime.restore(changed.commit.history, "undo");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 20});
    await runtime.restore(changed.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(document);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

  it("composes custom function packs into a workbook instance", async () => {
    const f = fixture([TEST_DOUBLEUP_FUNCTION_PACK]);
    try {

    await f.write(0, 0, "=DOUBLEUP(21)");

    expect(f.value(0, 0)).toBe(42);
    } finally {f.runtime.dispose();}
  });

  it("keeps unregistered custom functions isolated from other workbook instances", async () => {
    const f = fixture([]);
    try {

    await f.write(0, 0, "=DOUBLEUP(21)");

    const value = f.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value;
    expect(value).toMatchObject({kind: "error"});
    expect((value as {readonly type: ErrorType}).type).toBe(ErrorType.NAME);
    } finally {f.runtime.dispose();}
  });

function fixture(packs: readonly FormulaFunctionPack[] = fullPreset) {
  let runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: packs}, () => {});
  const load = (document: unknown) => {
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: packs}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    return loaded.runtime;
  };
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error(JSON.stringify(result));
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = load(JSON.parse(JSON.stringify(after)));
    try {expect(loaded.snapshot().document()).toEqual(after); compareCells(loaded, runtime);} finally {loaded.dispose();}
  }
  return {get runtime() {return runtime;}, commit,
    write: (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]}),
    value: (row: number, col: number) => {
      const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
      return value && typeof value === "object" && value.kind === "number" ? value.value : value;
    },
    replace: (document: unknown) => {const replacement = load(document); runtime.dispose(); runtime = replacement;},
  };
}
function compareCells(left: WorkbookRuntime, right: WorkbookRuntime) {
  for (let row = 0; row < 4; row++) for (let col = 0; col < 6; col++) expect(left.snapshot().cell(sheetId, {row, col})).toEqual(right.snapshot().cell(sheetId, {row, col}));
}

function requiredCell<T>(cells: CellStore<T>, row: number, col: number) {
  const cell = readStoredCell(cells, row, col);
  if (!cell.present) throw new Error("Expected retained cell record");
  return cell.value;
}
