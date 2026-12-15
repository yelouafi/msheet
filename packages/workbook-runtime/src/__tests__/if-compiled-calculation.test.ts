import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime} from "../index";
import {logicalStorageData} from "./helpers/logical-storage-data";
import {readStoredCell} from "../internal/cell-store";

const sheetId = "sheet-1";
const fallbackPacks: readonly FormulaFunctionPack[] = FORMULA_FUNCTION_PACKS.map(pack => ({
  ...pack,
  functions: pack.functions?.map(definition => ({...definition, compiledCall: undefined})),
}));

function compare(compiled: WorkbookRuntime, fallback: WorkbookRuntime) {
  const left = compiled.read().state, right = fallback.read().state;
  expect(compiled.snapshot().document()).toEqual(fallback.snapshot().document());
  for (const key of ["cells", "dependencies", "readIndex", "formulaEvaluations", "spillAnchors", "volatileFormulas"] as const)
    expect(logicalStorageData(left.calculation[key]), key).toEqual(logicalStorageData(right.calculation[key]));
  expect(left.evaluation).toEqual(right.evaluation);
}

it("matches forced interpreter fallback for mixed eager and lazy calls through switches, copy, history and reload", async () => {
  vi.useFakeTimers({toFake: ["Date"]});
  vi.setSystemTime(new Date("2024-01-01T00:00:00Z"));
  vi.spyOn(Math, "random").mockReturnValue(0.5);
  const compiled = new WorkbookRuntime({rows: 20, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const fallback = new WorkbookRuntime({rows: 20, cols: 20, formulaFunctionPacks: fallbackPacks}, () => {});
  const both = [compiled, fallback];
  const execute = async (command: Parameters<WorkbookRuntime["execute"]>[0]) => {
    const results = await Promise.all(both.map(runtime => runtime.execute(command)));
    expect(results.map(result => result.status)).toEqual(["committed", "committed"]);
    compare(compiled, fallback);
    return results;
  };
  try {
    await execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "TRUE"}, {row: 0, col: 1, input: "7"}, {row: 0, col: 2, input: "7"},
      {row: 0, col: 3, input: "=IF(A1,B1,C1)"},
      {row: 0, col: 4, input: "=1+IF(A1,B1,C1)"},
      {row: 0, col: 5, input: "=IF(A1,IF(B1>0,B1,C1),C1)"},
      {row: 0, col: 6, input: "=IF(A1,SUM(B1:C1),C1)"},
      {row: 0, col: 7, input: "=ABS(IF(A1,-B1,C1))"},
      {row: 0, col: 8, input: "=ROUND(ABS(B1)+0.49)"},
      {row: 0, col: 9, input: "=IF(A1,ROUND(B1),ABS(C1))"},
      {row: 0, col: 10, input: "=ROUND(B1)"},
      {row: 0, col: 11, input: "=SQRT(ABS(B1))"},
      {row: 0, col: 12, input: "=MOD(-B1,C1)"},
      {row: 0, col: 13, input: '=LEN("😀"&B1)'},
      {row: 0, col: 14, input: "=ISNUMBER(IF(A1,1/0,B1))"},
      {row: 0, col: 15, input: "=ISNUMBER(1/0)"},
      {row: 0, col: 16, input: "=IF(A1,SUM(B1:C1),LEN(B1))"},
      {row: 0, col: 17, input: "=LEN(B1:B2)"},
      {row: 0, col: 18, input: '=LEFT("abcd",2)&UPPER("ef")'},
      {row: 0, col: 19, input: "=PI()+POWER(B1,2)"},
      {row: 1, col: 3, input: "=IF(A1,B1,C1)"},
      {row: 3, col: 0, input: "=ISERROR(1/0)"},
      {row: 3, col: 1, input: "=DATE(2024,1,2)"},
      {row: 3, col: 2, input: "=PMT(0.1,1,110,,1)"},
      {row: 3, col: 3, input: "=NORM.S.DIST(1.333333,TRUE)"},
      {row: 3, col: 4, input: "=TODAY()+5"},
    ]});
    const retained = compiled.read().state;
    const switched = await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "FALSE"}]});
    const previous = readStoredCell(retained.calculation.dependencies[sheetId], 0, 3);
    const current = readStoredCell(compiled.read().state.calculation.dependencies[sheetId], 0, 3);
    expect(previous.present && current.present).toBe(true);
    if (previous.present && current.present) {
      expect(previous.value.values).not.toEqual(current.value.values);
      expect(previous.value.functions).toEqual([{id: "if", volatile: false}]);
      expect(current.value.functions).toEqual([{id: "if", volatile: false}]);
    }
    expect(compiled.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 7});
    expect(compiled.snapshot().cell(sheetId, {row: 0, col: 7})?.value).toEqual({kind: "number", value: 7});
    expect(compiled.snapshot().cell(sheetId, {row: 0, col: 14})?.value).toBe(true);
    expect(compiled.snapshot().cell(sheetId, {row: 0, col: 15})?.value).toBe(false);
    const mixedTrace = readStoredCell(compiled.read().state.calculation.dependencies[sheetId], 0, 7);
    expect(mixedTrace.present).toBe(true);
    if (mixedTrace.present) expect(mixedTrace.value.functions).toEqual([{id: "abs", volatile: false}, {id: "if", volatile: false}]);
    for (let index = 0; index < both.length; index++) {
      const result = switched[index];
      if (result.status !== "committed") throw Error("Expected branch edit");
      expect((await both[index].restore(result.commit.history, "undo")).status).toBe("committed");
    }
    compare(compiled, fallback);
    for (let index = 0; index < both.length; index++) {
      const result = switched[index];
      if (result.status !== "committed") throw Error("Expected branch edit");
      expect((await both[index].restore(result.commit.history, "redo")).status).toBe("committed");
    }
    compare(compiled, fallback);
    await execute({kind: "range.copy", sourceSheetId: sheetId, targetSheetId: sheetId,
      sourceRange: {start: {row: 0, col: 3}, end: {row: 0, col: 16}}, targetStart: {row: 2, col: 3}});
    await execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    expect(compiled.snapshot().cell(sheetId, {row: 1, col: 3})?.value).toEqual({kind: "number", value: 7});
    await execute({kind: "cells.write", sheetId, writes: [
      {row: 2, col: 0, input: "1"}, {row: 2, col: 1, input: "13"}, {row: 2, col: 2, input: "21"},
      {row: 1, col: 7, input: "=IF(A2:A3>0,B2:B3,C2:C3)"},
    ]});
    expect(compiled.snapshot().cell(sheetId, {row: 1, col: 7})?.value).toEqual({kind: "number", value: 7});
    expect(compiled.snapshot().cell(sheetId, {row: 2, col: 7})?.value).toEqual({kind: "number", value: 13});
    const rangeEdit = await execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "-1"}]});
    expect(compiled.snapshot().cell(sheetId, {row: 2, col: 7})?.value).toEqual({kind: "number", value: 21});
    for (let index = 0; index < both.length; index++) {
      const result = rangeEdit[index]; if (result.status !== "committed") throw Error("Expected range edit");
      expect((await both[index].restore(result.commit.history, "undo")).status).toBe("committed");
    }
    compare(compiled, fallback);
    expect(compiled.snapshot().cell(sheetId, {row: 2, col: 7})?.value).toEqual({kind: "number", value: 13});
    for (let index = 0; index < both.length; index++) {
      const result = rangeEdit[index]; if (result.status !== "committed") throw Error("Expected range edit");
      expect((await both[index].restore(result.commit.history, "redo")).status).toBe("committed");
    }
    compare(compiled, fallback);
    expect(compiled.snapshot().cell(sheetId, {row: 2, col: 7})?.value).toEqual({kind: "number", value: 21});
    await execute({kind: "range.copy", sourceSheetId: sheetId, targetSheetId: sheetId,
      sourceRange: {start: {row: 1, col: 7}, end: {row: 1, col: 7}}, targetStart: {row: 6, col: 7}});
    await execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "TRUE"}]});
    expect(compiled.snapshot().cell(sheetId, {row: 1, col: 3})?.value).toEqual({kind: "number", value: 7});
    const document = compiled.snapshot().document();
    for (const packs of [FORMULA_FUNCTION_PACKS, fallbackPacks]) {
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {formulaFunctionPacks: packs, resultAgreement: "strict"}, () => {});
      expect(loaded.status).toBe("loaded");
      if (loaded.status === "loaded") {
        try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
      }
    }
  } finally {compiled.dispose(); fallback.dispose(); vi.restoreAllMocks(); vi.useRealTimers();}
});
