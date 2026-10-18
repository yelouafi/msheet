import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { strictReload } from "./helpers/strict-reload";

const CALC = {kind: "error", type: "#CALC!"};
const a1 = (runtime: WorkbookRuntime) => runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value;
/** The workbook reloads strictly, the formula still being a resource error that recomputation agrees with. */
const expectStrictResourceError = (runtime: WorkbookRuntime, options: object) => {
  const reloaded = strictReload(runtime, options, [{sheetId: "sheet-1", row: 0, col: 0}]);
  expect(reloaded.report).toMatchObject({resourceErrors: 1, changedCells: 0});
  expect(reloaded.values).toEqual([CALC]);
};

it("shows expression-step exhaustion as the formula's #CALC! and keeps the command queue healthy", async () => {
  const options = {calculationLimits: {maxExpressionSteps: 2}};
  const runtime = new WorkbookRuntime(options, () => {}), before = runtime.read().state;
  let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+2"}]})).toMatchObject({status: "committed"});
  expect(runtime.read().state).not.toBe(before); expect(publications).toBe(1);
  expect(a1(runtime)).toMatchObject(CALC);
  expectStrictResourceError(runtime, options);
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1"}]})).toMatchObject({status: "committed"});
  expect(publications).toBe(2);
  expect(a1(runtime)).toEqual({kind: "number", value: 1});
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
  "=SUM(CHOOSEROWS(B1:C1,1))",
  "=SUM(SORT(B1:C1))",
  "=SUM(UNIQUE(B1:C1))",
  "=SUM(TRANSPOSE(B1:C1))",
  "=SUM(TOROW(B1:C1))",
  "=SUM(TOCOL(B1:C1))",
  "=SUM(WRAPROWS(B1:C1,1))",
  "=SUM(WRAPCOLS(B1:C1,1))",
])("shows intermediate lifting allocation from %s as the formula's #CALC!", async input => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: {maxMaterializedCells: 3}};
  const runtime = new WorkbookRuntime(options, () => {});
  let publications = 0;
  runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]})).toMatchObject({status: "committed"});
  expect(publications).toBe(1);
  expect(a1(runtime)).toMatchObject(CALC);
  expectStrictResourceError(runtime, options);
  // The same range without an intermediate lifted result fits the allowance.
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=SUM(B1:C1)"}]}))
    .toMatchObject({status: "committed"});
  expect(a1(runtime)).toEqual({kind: "number", value: 0});
});

it.each(["=SUM(DROP(B1:C1,,1))", "=SUM(CHOOSECOLS(B1:C1,1))"])(
  "charges one computed-array evaluation for %s",
  async input => {
    const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: {maxMaterializedCells: 3}};
    const runtime = new WorkbookRuntime(options, () => {});
    try {
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]})).status)
        .toBe("committed");
      expect(a1(runtime)).toEqual({kind: "number", value: 0});
      expect(strictReload(runtime, options).report).toMatchObject({resourceErrors: 0, changedCells: 0});
    } finally {runtime.dispose();}

    const tightOptions = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: {maxMaterializedCells: 2}};
    const tight = new WorkbookRuntime(tightOptions, () => {});
    try {
      expect((await tight.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]})).status)
        .toBe("committed");
      expect(a1(tight)).toMatchObject(CALC);
      expectStrictResourceError(tight, tightOptions);
    } finally {tight.dispose();}
  },
);

it.each([
  "=SEQUENCE(3,3)", "=RANDARRAY(3,3)", "={1,2;3,4}",
  "=SUM(EXPAND(B1:B1,3,3,0))", "=SUM(MAKEARRAY(3,3,LAMBDA(r,c,r+c)))",
  "=SUM(MUNIT(3))", "=SUM(HSTACK(1,2,3,4))", "=SUM(VSTACK(1,2,3,4))",
])("shows oversized allocation from %s as the formula's #CALC!", async input => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: {maxArrayCells: 3}};
  const runtime = new WorkbookRuntime(options, () => {});
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]})).toMatchObject({status: "committed"});
  expect(a1(runtime)).toMatchObject(CALC);
  expect(runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toBeUndefined();
  expectStrictResourceError(runtime, options);
});
