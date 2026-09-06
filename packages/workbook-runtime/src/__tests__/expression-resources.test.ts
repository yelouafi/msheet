import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";

it("rejects expression-step exhaustion atomically and recovers the command queue", async () => {
  const runtime = new WorkbookRuntime({calculationLimits: {maxExpressionSteps: 2}}, () => {}), before = runtime.read().state;
  let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+2"}]}))
    .toMatchObject({status: "rejected", code: "calculationLimit", message: expect.stringContaining("maxExpressionSteps")});
  expect(runtime.read().state).toBe(before); expect(publications).toBe(0);
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1"}]})).toMatchObject({status: "committed"});
  expect(publications).toBe(1);
});

it.each([
  "=SUM(B1:C1+1)", "=SUM(B1:C1>0)", "=SUM(ABS(B1:C1))",
  "=SUM(IF(B1:C1,1,0))", "=SUM(IFERROR(B1:C1,0))", "=SUM(NOT(B1:C1))",
  "=SUM(IMEXP(B1:C1))",
  "=SUM(IMDIV(B1:C1,1))",
  "=SUM(IMPOWER(B1:C1,2))",
  "=SUM(SERIESSUM(B1:C1,1,1,1))",
  "=SUM(FVSCHEDULE(B1:C1,0))",
  "=SUM(VALUETOTEXT(B1:C1))",
  "=SUM(TEXTBEFORE(B1:C1,\",\",1,0,0,\"\"))",
  "=SUM(REGEXEXTRACT(B1:C1,\".*\"))",
  "=SUM(REGEXREPLACE(B1:C1,\".*\",\"x\"))",
  "=SUM(REGEXTEST(B1:C1,\".*\"))",
  "=SUM(REGEXMATCH(B1:C1,\".*\"))",
  "=SUM(MAP(B1:C1,LAMBDA(x,x)))",
  "=SUM(SCAN(0,B1:C1,LAMBDA(a,x,a)))",
  "=SUM(BYROW(B1:C1,LAMBDA(x,1)))",
  "=SUM(BYCOL(B1:C1,LAMBDA(x,1)))",
  "=SUM(TAKE(B1:C1,1))",
  "=SUM(DROP(B1:C1,,1))",
  "=SUM(CHOOSECOLS(B1:C1,1))",
  "=SUM(CHOOSEROWS(B1:C1,1))",
  "=SUM(SORT(B1:C1))",
  "=SUM(UNIQUE(B1:C1))",
  "=SUM(TRANSPOSE(B1:C1))",
  "=SUM(TOROW(B1:C1))",
  "=SUM(TOCOL(B1:C1))",
  "=SUM(WRAPROWS(B1:C1,1))",
  "=SUM(WRAPCOLS(B1:C1,1))",
])("rejects cumulative intermediate lifting allocation from %s", async input => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS,
    calculationLimits: {maxMaterializedCells: 3}}, () => {});
  const before = runtime.read().state;
  let publications = 0;
  runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]}))
    .toMatchObject({status: "rejected", code: "calculationLimit", message: expect.stringContaining("maxMaterializedCells")});
  expect(runtime.read().state).toBe(before);
  expect(publications).toBe(0);
  // The same range without an intermediate lifted result fits the allowance.
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=SUM(B1:C1)"}]}))
    .toMatchObject({status: "committed"});
});

it.each([
  "=SEQUENCE(3,3)", "=RANDARRAY(3,3)", "={1,2;3,4}",
  "=SUM(EXPAND(B1:B1,3,3,0))", "=SUM(MAKEARRAY(3,3,LAMBDA(r,c,r+c)))",
  "=SUM(MUNIT(3))", "=SUM(HSTACK(1,2,3,4))", "=SUM(VSTACK(1,2,3,4))",
])("rejects oversized allocation from %s", async input => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: {maxArrayCells: 3}}, () => {});
  const before = runtime.read().state;
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]}))
    .toMatchObject({status: "rejected", code: "calculationLimit", message: expect.stringContaining("maxArrayCells")});
  expect(runtime.read().state).toBe(before);
});
