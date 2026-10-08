import {expect, it} from "vitest";
import {captureWorkbookFormulaFunctionPacks, createWorkbookRuntime, loadWorkbookRuntime, validateWorkbookDocument, type WorkbookFormulaFunctionPacks} from "../index";

it("reuses captured host definitions for construction, validation and loading after caller mutation", async () => {
  const definition = {id: "custom", canonicalName: "CUSTOM", category: "test", impl: () => ({kind: "number" as const, value: 7})};
  const capturedFormulaFunctionPacks = captureWorkbookFormulaFunctionPacks([{functions: [definition]}]);
  definition.impl = () => ({kind: "number", value: 99});
  const options = {capturedFormulaFunctionPacks}, runtime = createWorkbookRuntime(options, () => {});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=CUSTOM()"}]})).toMatchObject({status: "committed"});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
    const document = runtime.snapshot().document();
    expect(validateWorkbookDocument(document, options)).toMatchObject({status: "validated", document});
    const loaded = loadWorkbookRuntime(document, options, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("rejects copied or fabricated formula capabilities before creating a runtime", () => {
  const captured = captureWorkbookFormulaFunctionPacks([]);
  for (const token of [{}, {...captured}, JSON.parse(JSON.stringify(captured))]) {
    expect(() => createWorkbookRuntime({capturedFormulaFunctionPacks: token as WorkbookFormulaFunctionPacks}, () => {})).toThrow("captured host formula-function packs");
  }
});
