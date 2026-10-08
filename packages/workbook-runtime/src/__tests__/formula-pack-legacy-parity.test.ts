import {expect, it} from "vitest";
import {isError} from "@msheet/core/errors";
import {coerceToNumeric} from "@msheet/formula/coercion";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

const doubleup: FormulaFunctionPack = {name: "test-doubleup", functions: [{
  id: "doubleup", canonicalName: "DOUBLEUP", category: "test", parameters: [{kind: "numeric"}],
  signature: {parameters: [{id: "value"}]},
  impl(args, ctx, evaluate) {
    if (!args[0]) return ctx.numeric.fromNumber(0);
    const value = evaluate(args[0], ctx);
    if (isError(value)) return value;
    const numeric = coerceToNumeric(value, ctx.numeric);
    return isError(numeric) ? numeric : ctx.numeric.mul(numeric, ctx.numeric.fromNumber(2));
  },
}], localeBundles: [{locale: "fr", functions: {doubleup: {
  displayName: "DOUBLEPLUS", parseNames: ["DOUBLEX"], parameters: {value: "valeur"},
}}}]};

it("evaluates custom function packs without leaking them into other engine instances", async () => {
  const custom = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: [doubleup]}, () => {});
  const standard = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  try {
    await checkFormula(custom, [doubleup], "=DOUBLEUP(21)", {kind: "number", value: 42});
    await checkFormula(standard, fullPreset, "=DOUBLEUP(21)", {kind: "error", type: "#NAME?"});
    expect(custom.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 42});
  } finally {custom.dispose(); standard.dispose();}
});

it("can opt out of default packs and compose them explicitly", async () => {
  const bare = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: []}, () => {});
  const composed = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  try {
    await checkFormula(bare, [], "=SUM(1,2)", {kind: "error", type: "#NAME?"});
    await checkFormula(composed, fullPreset, "=SUM(1,2)", {kind: "number", value: 3});
    expect(bare.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toMatchObject({kind: "error", type: "#NAME?"});
  } finally {bare.dispose(); composed.dispose();}
});

async function checkFormula(runtime: ReturnType<typeof createWorkbookRuntime>, formulaFunctionPacks: readonly FormulaFunctionPack[], input: string, expected: object) {
  const sheetId = "sheet-1", point = {row: 0, col: 0}, before = runtime.snapshot().document();
  const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{...point, input}]});
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected formula write");
  expect(runtime.snapshot().cell(sheetId, point)?.value).toMatchObject(expected);
  const after = runtime.snapshot().document();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error("Expected formula reload");
  try {
    expect(loaded.runtime.snapshot().document()).toEqual(after);
    expect(loaded.runtime.snapshot().cell(sheetId, point)?.value).toMatchObject(expected);
  } finally {loaded.runtime.dispose();}
}
