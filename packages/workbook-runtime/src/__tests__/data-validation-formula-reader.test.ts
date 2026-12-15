import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import {FORMULA_FUNCTION_PACK as reference} from "@msheet/formula-pack-reference";
import {FORMULA_FUNCTION_PACK as logical} from "@msheet/formula-pack-logical";
import { FORMULA_FUNCTION_PACK as math } from "@msheet/formula-pack-math";
import { FORMULA_FUNCTION_PACK as information } from "@msheet/formula-pack-information";
import { prepareStructuralFormulaBindings } from "../features/structural-formula-bindings";
import { decodeDocumentFormulaBindings } from "../features/document-formula-binding";
import { AxisSplice } from "../internal/axis-splice";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { createCandidateValidationFormulaReader } from "../create-candidate-validation-formula-reader";
import { createFormulaEnvironment } from "../formula-environment";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { prepareWorkbookCommand } from "../prepare-command";

const registry = createFormulaEnvironment([aggregates, math, logical, reference, information]);
const origin = {row: 0, col: 0};
function reader(runtime: WorkbookRuntime, options = {}) {
  const limits = resolveCalculationLimits(options);
  return createCandidateValidationFormulaReader(runtime.read().state, registry, limits, createCalculationBudget(limits));
}

it("converts DV text-valued numeric operands with the workbook separators", () => {
  const runtime = new WorkbookRuntime({settings: {
    locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: ".", dateOrderPreference: "dmy",
  }}, () => {});
  try {
    const query = reader(runtime);
    expect(query.evaluate('="2,5"', "sheet-1", origin, origin, "threshold"))
      .toEqual({custom: true, operand: 2.5});
    expect(query.evaluate('="2.5"', "sheet-1", origin, origin, "threshold"))
      .toEqual({custom: true, operand: null});
    expect(runtime.snapshot().cell("sheet-1", origin)).toBeUndefined();
  } finally {runtime.dispose();}
});

it("evaluates prospective values with relative and absolute references without overwriting the validated cell", () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {}), before = runtime.read();
  const prepared = prepareWorkbookCommand(before, {kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "2"}, {row: 1, col: 0, input: "=A1+3"},
  ]}, registry);
  if (prepared.status !== "prepared") throw new Error(`Unexpected ${prepared.status}`);
  const limits = resolveCalculationLimits(), query = createCandidateValidationFormulaReader(prepared.state, registry, limits, createCalculationBudget(limits));
  expect(query.evaluate("=A1>$A$1", "sheet-1", {row: 1, col: 0}, origin, "rule")).toEqual({custom: true, operand: 1});
  expect(query.evaluate("=A1", "sheet-1", {row: 1, col: 0}, origin, "rule")).toEqual({custom: true, operand: 5});
  expect(runtime.read()).toBe(before);
});

it("resolves cross-sheet display names, scoped names, formula names and structured table references", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other Data"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "7"}]});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "4"}]});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", name: "Sales", start: origin, end: {row: 2, col: 0}});
  await runtime.execute({kind: "name.setRange", name: "Limit", sheetId: "sheet-2", start: origin});
  await runtime.execute({kind: "name.setFormula", name: "Double", sheetId: "sheet-1", baseCell: origin, refersTo: "=Limit*2"});
  const query = reader(runtime), run = (formula: string) => query.evaluate(formula, "sheet-1", origin, origin, "rule");
  expect(run("='Other Data'!A1").operand).toBe(7);
  expect(run("=Double").operand).toBe(14);
  expect(run("=SUM(Sales[Amount])").operand).toBe(7);
  expect(run("=sheet-2!A1").custom).toBe("error");
  await runtime.execute({kind: "name.setRange", name: "Limit", sheetId: "sheet-1", start: {row: 1, col: 0}, scope: {kind: "worksheet", sheetId: "sheet-1"}});
  expect(reader(runtime).evaluate("=Limit", "sheet-1", origin, origin, "rule").operand).toBe(3);
  expect(run("=Limit").operand).toBe(7);
});

it("separates formula errors from false results and bounds recursive defined names", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "name.setFormula", name: "Cycle", sheetId: "sheet-1", baseCell: origin, refersTo: "=Cycle"});
  const query = reader(runtime);
  for (const formula of ["=1/0", "=MissingName", "=Cycle", "=1+"]) expect(query.evaluate(formula, "sheet-1", origin, origin, "r")).toEqual({custom: "error", operand: null});
  expect(query.evaluate("=0", "sheet-1", origin, origin, "r")).toEqual({custom: false, operand: 0});
  expect(query.evaluate('="text"', "sheet-1", origin, origin, "r")).toEqual({custom: true, operand: null});
  await runtime.execute({kind: "name.setFormula", name: "First", sheetId: "sheet-1", baseCell: origin, refersTo: "=Second"});
  await runtime.execute({kind: "name.setFormula", name: "Second", sheetId: "sheet-1", baseCell: origin, refersTo: "=1"});
  expect(() => reader(runtime, {maxDynamicDepth: 1}).evaluate("=First", "sheet-1", origin, origin, "r")).toThrow("maxDynamicDepth");
});

it("propagates swallowed host resource exceptions and keeps failures sticky", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  // The range holds values: blank rows past the used ones cost nothing.
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [0, 1, 2].map(row => ({row, col: 0, input: "1"}))});
  for (const limits of [{maxArrayCells: 2}, {maxCellReads: 1}, {maxExpressionSteps: 1}]) {
    const query = reader(runtime, limits);
    expect(() => query.evaluate("=SUM(A1:A3)", "sheet-1", origin, origin, "r")).toThrow("Calculation limit");
    expect(() => query.evaluate("=1", "sheet-1", origin, origin, "r")).toThrow("Calculation limit");
  }
});

it("uses captured time and per-rule entropy without retaining a random cursor between checks", () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {}), query = reader(runtime);
  const first = query.evaluate("=RAND()", "sheet-1", origin, origin, "first");
  expect(first.operand).not.toBeNull();
  query.evaluate("=RAND()", "sheet-1", origin, origin, "other");
  expect(query.evaluate("=RAND()", "sheet-1", origin, origin, "first")).toEqual(first);
});

it("uses the first array/reference value for custom rules but requires scalar numeric operands", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "0"}, {row: 1, col: 1, input: "1"}]});
  const query = reader(runtime), run = (formula: string) => query.evaluate(formula, "sheet-1", origin, origin, "r");
  expect(run("={0,1}")).toEqual({custom: false, operand: null});
  expect(run("={1,0}")).toEqual({custom: true, operand: null});
  expect(run("=B1:B2")).toEqual({custom: false, operand: null});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "=1/0"}]});
  expect(reader(runtime).evaluate("=B1:B2", "sheet-1", origin, origin, "r")).toEqual({custom: "error", operand: null});
});


it("evaluates loaded structural bindings at their exact destination without reanchoring", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 6, col: 0, input: "7"}, {row: 11, col: 0, input: "12"},
    {row: 16, col: 0, input: "17"}, {row: 17, col: 0, input: "999"},
  ]});
  const host = {id: "sheet-1", name: "Sheet1"};
  const makeBudget = () => createCalculationBudget(resolveCalculationLimits());
  const programs = prepareStructuralFormulaBindings({formula: "=A6", anchor: origin, host, target: host},
    [{start: origin, end: {row: 14, col: 0}}], "row", new AxisSplice("insert", 29, 5, 1), makeBudget());
  const loaded = decodeDocumentFormulaBindings(JSON.parse(JSON.stringify(programs)), host.id,
    [{start: origin, end: {row: 15, col: 0}}], {rows: 30, cols: 10}, makeBudget());
  const query = reader(runtime), before = runtime.read();
  for (const [row, expected] of [[0, 7], [5, 12], [11, 17]]) {
    const binding = loaded.find(item => item.range.start.row <= row && item.range.end.row >= row)!;
    expect(query.evaluateBinding(binding, host.id, {row, col: 0}, "rule").operand).toBe(expected);
  }
  expect(runtime.read()).toBe(before);
});

it("propagates binding resolution limits and host mismatches without disabling validation", () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  const host = {id: "sheet-1", name: "Sheet1"};
  const binding = prepareStructuralFormulaBindings({formula: "=A6", anchor: origin, host, target: host},
    [{start: origin, end: {row: 14, col: 0}}], "row", new AxisSplice("insert", 29, 5, 1),
    createCalculationBudget(resolveCalculationLimits()))[0];
  const limited = reader(runtime, {maxDependencyEdges: 1});
  expect(() => limited.evaluateBinding(binding, host.id, origin, "rule")).toThrow("Calculation limit");
  expect(() => limited.evaluate("=1", host.id, origin, origin, "rule")).toThrow("Calculation limit");
  expect(() => reader(runtime).evaluateBinding(binding, "sheet-2", origin, "rule")).toThrow("host mismatch");
});

it("reads a live spill reference in validation formulas and preserves bounded failures", async () => {
  const runtime = new WorkbookRuntime({rows: 15, cols: 10}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "={1;2;3}"}]});
    expect(reader(runtime).evaluate("=SUM(A1#)", "sheet-1", origin, origin, "spill")).toEqual({custom: true, operand: 6});
    expect(() => reader(runtime, {maxArrayCells: 2}).evaluate("=IFERROR(SUM(A1#),0)", "sheet-1", origin, origin, "spill")).toThrow("maxArrayCells");
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "={1}"}]});
    expect(reader(runtime).evaluate("=SUM(A1#)", "sheet-1", origin, origin, "spill").operand).toBe(1);
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"}]});
    expect(reader(runtime).evaluate("=SUM(A1#)", "sheet-1", origin, origin, "spill").custom).toBe("error");
  } finally {runtime.dispose();}
});

it("rejects formula-looking imported literal text consistently with cell formulas", async () => {
  const options = {formulaFunctionPacks: [reference]}, seed = new WorkbookRuntime({rows: 15, cols: 10, ...options}, () => {});
  try {
    expect((await seed.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "'=7"}, {row: 0, col: 1, input: "=ROWS(A1#)"},
    ]})).status).toBe("committed");
    const current = seed.snapshot().document(), sheet = current.sheets["sheet-1"];
    const literal = sheet.cells.find(cell => cell.row === 0 && cell.col === 0)!;
    // XLSX string import retains the unprefixed input and explicit text source.
    if (literal.data.content.kind !== "literal") throw Error("Expected imported literal");
    const replacement = {...literal, data: {...literal.data, content: {...literal.data.content, input: "=7"}}};
    const document = {...current, sheets: {...current.sheets, "sheet-1": {...sheet,
      cells: sheet.cells.map(cell => cell === literal ? replacement : cell)}}};
    const loaded = WorkbookRuntime.fromDocument(document, options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toMatchObject({kind: "error", type: "#REF!"});
      expect(reader(loaded.runtime).evaluate("=ROWS(A1#)", "sheet-1", origin, origin, "text")).toEqual({custom: "error", operand: null});
    } finally {loaded.runtime.dispose();}
  } finally {seed.dispose();}
});

it("keeps blank validation formula results distinct from cell formula zero", () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  try {
    const query = reader(runtime);
    expect(query.evaluate("=ISBLANK(A1)", "sheet-1", origin, origin, "blank")).toEqual({custom: true, operand: 1});
    expect(query.evaluate("=A1", "sheet-1", origin, origin, "blank")).toEqual({custom: false, operand: 0});
    expect(query.evaluate("=IF(FALSE,1,A1)", "sheet-1", origin, origin, "blank")).toEqual({custom: false, operand: 0});
    expect(query.evaluate('=A1=""', "sheet-1", origin, origin, "blank")).toEqual({custom: true, operand: 1});
    expect(runtime.snapshot().cell("sheet-1", origin)).toBeUndefined();
  } finally {runtime.dispose();}
});

it("keeps final text rule truthiness but exposes an IF empty-text condition as an error", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: [logical]}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: '=IF(FALSE,1,"")'}]})).status).toBe("committed");
    const query = reader(runtime);
    expect(query.evaluate('="FALSE"', "sheet-1", origin, origin, "r")).toEqual({custom: true, operand: null});
    expect(query.evaluate('=""', "sheet-1", origin, origin, "r")).toEqual({custom: false, operand: null});
    expect(query.evaluate('=IF(A1,TRUE,FALSE)', "sheet-1", origin, origin, "r")).toEqual({custom: "error", operand: null});
  } finally {runtime.dispose();}
});

it.each([
  ["=Sheet1!$C:$C", {start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}],
  ["=Sheet1!$5:$5", {start: {row: 4, col: 0}, end: {row: 4, col: 16383}}],
] as const)("R3 list formula %s returns its whole reference extent without materializing cells", async (refersTo, range) => {
  const runtime = new WorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    expect((await runtime.execute({kind: "name.setFormula", name: "Choices", sheetId: "sheet-1", baseCell: origin, refersTo})).status).toBe("committed");
    const query = reader(runtime, {maxMaterializedCells: 50_000});
    expect(query.resolveListFormula(refersTo, "sheet-1", origin, "rule")).toEqual({areas: [{sheetId: "sheet-1", range}]});
    expect(query.resolveListName("Choices", "sheet-1", origin, "rule")).toEqual({areas: [{sheetId: "sheet-1", range}]});
    expect(runtime.snapshot().sheet("sheet-1")).toMatchObject({rows: 100, columns: 26});
  } finally {runtime.dispose();}
});
