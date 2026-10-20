import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("preserves IF/LET and formula-name reference identity without losing lexical shadows", async () => {
  const options = {formulaFunctionPacks: [...FORMULA_FUNCTION_PACKS, {functions: [{id: "nullvalue", canonicalName: "NULLVALUE", category: "test", impl: () => null}]}]}, runtime = createWorkbookRuntime(options, () => {}), sheetId = "sheet-1";
  try {
    for (const [name, refersTo] of [["AnchorFormula", "=$A$1"], ["AnchorAlias", "=AnchorFormula"], ["AnchorIf", "=IF($C$1,$A$1,1/0)"], ["EmptyResult", '=IF(FALSE,1,"")']])
      expect((await runtime.execute({kind: "name.setFormula", name, sheetId, baseCell: {row: 0, col: 0}, refersTo})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 19, input: "=SUM(LET(flag,C1,IF(flag,A1,B1))#)"},
      {row: 0, col: 21, input: "=SUM(IF({TRUE},A1,B1)#)"}, {row: 0, col: 20, input: "=SUM(LET(flag,C1,IF(flag,A1,B1)#))"}, {row: 0, col: 0, input: "=SEQUENCE(2)"}, {row: 0, col: 2, input: "TRUE"},
      {row: 0, col: 3, input: "=SUM(AnchorFormula#)"}, {row: 0, col: 4, input: "=SUM(AnchorAlias#)"}, {row: 0, col: 5, input: "=SUM(AnchorIf#)"},
      {row: 0, col: 6, input: "=LET(x,IF(C1,A1,1/0),SUM(x#))"}, {row: 0, col: 7, input: "=SUM(LET(x,IF(C1,A1,1/0),x)#)"},
      {row: 0, col: 8, input: "=LET(AnchorFormula,7,SUM(AnchorFormula#))"}, {row: 0, col: 9, input: "=LET(AnchorFormula,1/0,SUM(AnchorFormula#))"},
      {row: 0, col: 10, input: '=""'}, {row: 0, col: 11, input: "=LET(AnchorFormula,INDEX(K1:K1,1),SUM(AnchorFormula#))"},
      {row: 0, col: 12, input: "=SUM(EmptyResult#)"}, {row: 0, col: 13, input: "=LET(AnchorFormula,NULLVALUE(),SUM(AnchorFormula#))"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 21})?.value).toMatchObject({kind: "error", type: "#VALUE!"});
    const results = () => [3, 4, 5, 6, 7, 8, 9, 11, 12, 13, 19, 20].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value);
    expect(results()).toEqual([3, 3, 3, 3, 3, "#VALUE!", "#DIV/0!", 0, "#VALUE!", "#VALUE!", 3, 3].map(value => typeof value === "number" ? {kind: "number", value} : {kind: "error", type: value}));
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=SEQUENCE(3)"}]})).status).toBe("committed");
    expect(results().slice(0, 5)).toEqual(Array.from({length: 5}, () => ({kind: "number", value: 6})));
    const document = runtime.snapshot().document(), loaded = loadWorkbookRuntime(document, options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    expect(loaded.runtime.snapshot().document()).toEqual(document); loaded.runtime.dispose();
    expect((await runtime.execute({kind: "name.setFormula", name: "AnchorAlias", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=AnchorAlias"})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.value).toMatchObject({kind: "error", type: "#CYCLE!"});
    expect((await runtime.execute({kind: "name.setFormula", name: "AnchorAlias", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=AnchorFormula"})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.value).toEqual({kind: "number", value: 6});
  } finally {runtime.dispose();}
});

it("keeps the existing named-formula depth limit atomic under reference intent", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: {maxDynamicDepth: 1}}, () => {}), sheetId = "sheet-1";
  try {
    for (const [name, refersTo] of [["AnchorFormula", "=$A$1"], ["AnchorAlias", "=AnchorFormula"]])
      expect((await runtime.execute({kind: "name.setFormula", name, sheetId, baseCell: {row: 0, col: 0}, refersTo})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "={1;2}"}]})).status).toBe("committed");
    const before = runtime.snapshot().document();
    expect(await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "=SUM(AnchorAlias#)"}]}))
      .toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxDynamicDepth"});
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});
