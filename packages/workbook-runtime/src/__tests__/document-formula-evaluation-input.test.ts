import {expect, it} from "vitest";
import {CALCULATION_SEMANTICS_VERSION, createWorkbookRuntime, importWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {decodeDocumentEvaluation, decodeFormulaEvaluationInput} from "../model/document-evaluation";

it("decodes only formula clock and seed while retaining the workbook semantics stamp", () => {
  expect(decodeDocumentEvaluation({timeZoneOffsetMinutes: 0, time: 0, randomSeed: 0, calculationSemantics: 3})).toEqual({timeZoneOffsetMinutes: 0, time: 0, randomSeed: 0, calculationSemantics: 3});
  for (const time of [-8640000000000000, 0, 8640000000000000]) {
    expect(decodeFormulaEvaluationInput({timeZoneOffsetMinutes: 0, time, randomSeed: 4294967295})).toEqual({timeZoneOffsetMinutes: 0, time, randomSeed: 4294967295});
  }
  for (const patch of [{time: Infinity}, {time: 8640000000000001}, {timeZoneOffsetMinutes: 0, time: -8640000000000001, randomSeed: 0}, {time: 0.5}, {randomSeed: -1},
    {randomSeed: 4294967296}, {randomSeed: 1.5}, {calculationSemantics: 3}, {other: true}]) {
    expect(() => decodeFormulaEvaluationInput({timeZoneOffsetMinutes: 0, time: 0, randomSeed: 0, ...patch})).toThrow("Invalid document evaluation inputs.");
  }
  const input = {timeZoneOffsetMinutes: 0, time: 0, randomSeed: 1}, decoded = decodeFormulaEvaluationInput(input);
  input.randomSeed = 99;
  expect(decoded).toEqual({timeZoneOffsetMinutes: 0, time: 0, randomSeed: 1});
  expect(Object.isFrozen(decoded)).toBe(true);
});

it("rejects a workbook calculation semantics stamp in a per-formula evaluation record", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+1"}]})).status).toBe("committed");
    const document = runtime.snapshot().document();
    expect(document.results.formulaEvaluations["sheet-1"]).toHaveLength(1);
    expect(document.results.cells["sheet-1"]).toEqual([{row: 0, col: 0, data: {value: {kind: "number", value: 2}}}]);
    const tampered = {...document, results: {...document.results, formulaEvaluations: {"sheet-1": [
      {row: 0, col: 0, data: {...document.results.formulaEvaluations["sheet-1"][0].data, calculationSemantics: 3}},
    ]}}};
    const loaded = loadWorkbookRuntime(tampered, {resultAgreement: "strict"}, error => {throw error;});
    if (loaded.status === "loaded") loaded.runtime.dispose();
    expect(loaded).toEqual({status: "rejected", code: "invalidDocument", message: "Invalid document evaluation inputs."});
    expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});

it.each([undefined, 2])("imports fresh workbook evaluation inputs with stamp %s without publishing it in formula records", async calculationSemantics => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+1"}]})).status).toBe("committed");
    const source = runtime.snapshot().document(), {results, ...authored} = source;
    expect(results.evaluation.calculationSemantics).toBe(CALCULATION_SEMANTICS_VERSION);
    const imported = importWorkbookRuntime({authored, retainedPivots: {}, evaluation: {timeZoneOffsetMinutes: 0, time: 0, randomSeed: 1, ...(calculationSemantics === undefined ? {} : {calculationSemantics})}}, {}, error => {throw error;});
    expect(imported.status, JSON.stringify(imported)).toBe("loaded");
    if (imported.status !== "loaded") throw new Error(imported.message);
    try {
      const document = imported.runtime.snapshot().document();
      expect(document.results.formulaEvaluations["sheet-1"]).toEqual([
        {row: 0, col: 0, data: {timeZoneOffsetMinutes: 0, time: 0, randomSeed: 1}},
      ]);
      expect(document.results.cells["sheet-1"]).toEqual([{row: 0, col: 0, data: {value: {kind: "number", value: 2}}}]);
      expect(document.results.evaluation).toEqual({timeZoneOffsetMinutes: 0, time: 0, randomSeed: 1, calculationSemantics: CALCULATION_SEMANTICS_VERSION});
      expect(document.sheets).toEqual(source.sheets);
      const loaded = loadWorkbookRuntime(document, {resultAgreement: "strict"}, error => {throw error;});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw new Error(loaded.message);
      try {expect(loaded.runtime.snapshot().document()).toEqual(document);}
      finally {loaded.runtime.dispose();}
    } finally {imported.runtime.dispose();}
    expect(runtime.snapshot().document()).toEqual(source);
  } finally {runtime.dispose();}
});
