import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {captureEvaluationClock} from "@msheet/core/temporal";
import {numberBackend} from "@msheet/core/numeric";
import {resolveValueConversion} from "@msheet/formula/coercion";
import type {EvalContext} from "@msheet/formula/eval-context";
import {evaluateFormulaRootResult, evaluateScalarInstructions} from "@msheet/formula/evaluator";
import {cancelsAtFormulaRoot} from "@msheet/formula/near-zero";
import {parse} from "@msheet/formula/parser";
import {tokenize} from "@msheet/formula/tokenizer";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {FormulaProgramCompiler} from "../internal/formula-program-compiler";
import * as storedPrograms from "../internal/stored-formula-program";
import {uniformRows} from "@msheet/formula/reference-value";
import * as scalarPlans from "../internal/scalar-program-template";
import {PackedGraphCodec} from "../internal/packed-graph";
import type {FormulaProgram} from "../model/formula-program";
import {createFormulaEnvironment} from "../formula-environment";
import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("publishes positive zero at the cancelling root and preserves parenthesised arithmetic", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=0.5-0.4-0.1"},
      {row: 1, col: 0, input: "=(0.5-0.4-0.1)"},
      {row: 0, col: 1, input: "=A1*1E18"},
    ]})).status).toBe("committed");
    expect([0, 1].map(row => runtime.snapshot().cell("sheet-1", {row, col: 0})?.value)).toEqual([
      {kind: "number", value: 0}, {kind: "number", value: -2.7755575615628914e-17},
    ]);
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 0});
  } finally {runtime.dispose();}
});

const n = (value: number) => ({kind: "number" as const, value});
const sheetId = "sheet-1", origin = {row: 0, col: 0};
const registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS);
const scalarCases: readonly [string, number | boolean | string][] = [
  ["=1+7*2^-52-1", 0], ["=1+8*2^-52-1", 1.7763568394002505e-15],
  ["=2+7*2^-51-2", 0], ["=2+8*2^-51-2", 3.552713678800501e-15],
  ["=1.5+7*2^-52-1.5", 0], ["=1.5+8*2^-52-1.5", 1.7763568394002505e-15],
  ["=100000-99999.9999999999", 0], ["=1E-5+3E-20-1E-5", 3.049318610115481e-20],
  ["=1+1E-15-1", 0], ["=1+2E-15-1", 1.9984014443252818e-15],
  ["=0.5-0.4-0.1", 0], ["=0.1+0.2-0.3", 0], ["=0.3-(0.1+0.2)", 0],
  ["=+0.5-0.4-0.1", 0], ["=G1-G2", 0], ["=2-1.1-0.9", 0], ["=1-(1-1E-16)", 0],
  ["=(0.5-0.4-0.1)", -2.7755575615628914e-17],
  ["=1*(0.5-0.4-0.1)", -2.7755575615628914e-17],
  ["=(0.5-0.4-0.1)*1", -2.7755575615628914e-17],
  ["=-(0.5-0.4-0.1)", 2.7755575615628914e-17],
  ["=0.5-0.4-0.1+0", -2.7755575615628914e-17],
  ["=0.5-0.4-0.1+1E-20", -2.7745575615628914e-17],
  ["=0.5-0.4-0.1=0", false], ['=0.5-0.4-0.1&""', "-2.77555756156289E-17"],
  ["=(0.5-0.4)-0.1", 0], ["=2-(2-12*2^-52)", 0],
  ["=2-(2-20*2^-52)", 4.440892098500626e-15], ["=1-(1-12*2^-53)", 0],
  ["=1-(1-16*2^-53)", 1.7763568394002505e-15],
  ["=0+1E-20", 1e-20], ["=-1E-20-0", -1e-20],
  ["=-(1+7*2^-52)+1", 0], ["=-(1+8*2^-52)+1", -1.7763568394002505e-15],
];
const fallbackCases: readonly [string, number][] = [
  ["=IF(TRUE,0.5-0.4-0.1)", -2.7755575615628914e-17],
  ["=MAX(0.5-0.4-0.1,-1)", -2.7755575615628914e-17],
  ["=ABS(G1-G2)", 5.551115123125783e-17],
  ["=LET(a,0.5,a-0.4-0.1)", -2.7755575615628914e-17],
  ["=SUM(G3:G4)-SUM(G5:G5)-G6", -2.7755575615628914e-17],
  ["=SUM(0.5,-0.4,-0.1)", 0], // NZ-2: SUM intrinsically snaps its last numeric step.
  ['=SUMIF(H1:H3,1,I1:I3)', -2.7755575615628914e-17],
  ['=SUMPRODUCT(I1:I3)', -2.7755575615628914e-17],
  ['=AVERAGE(I1:I3)', -9.25185853854297e-18],
  ['=SUMIF(H1:H1,1,I1:I1)-SUMIF(H2:H2,1,J1:J1)-J2', 0],
];
const sources = [
  {row: 0, col: 9, input: "0.4"}, {row: 1, col: 9, input: "0.1"},
  {row: 0, col: 6, input: "0.3"}, {row: 1, col: 6, input: "=0.1+0.2"},
  {row: 2, col: 6, input: "0.5"}, {row: 3, col: 6, input: "-0.4"},
  {row: 4, col: 6, input: "0.1"}, {row: 5, col: 6, input: "0"},
  ...["0.5", "-0.4", "-0.1"].flatMap((input, row) => [{row, col: 7, input: "1"}, {row, col: 8, input}]),
];

it.each(scalarCases)("matches the AST, compiled executable and instruction oracle for %s", (formula, expected) => {
  const compiler = new FormulaProgramCompiler(registry);
  const context: EvalContext = {clock: captureEvaluationClock(new Date("2026-12-16T12:00:00Z")), numeric: numberBackend,
    conversion: resolveValueConversion({locale: "en-US"}, numberBackend), currentSheet: "Sheet1", functionRegistry: registry,
    getCellValue: (_sheet, row) => row === 0 ? n(0.3) : n(0.30000000000000004), getRangeValues: () => []};
  try {
    const ast = parse(tokenize(formula.slice(1)), {functionRegistry: registry});
    const oracle = typeof expected === "number" ? n(expected) : expected;
    expect(evaluateFormulaRootResult(ast, context, cancelsAtFormulaRoot(ast)).value).toEqual(oracle);
    const captured = compiler.compile(formula.slice(1));
    expect(captured.kind).toBe("compiled");
    const plan = scalarPlans.scalarProgramTemplate(captured.capture.template);
    expect(plan).toBeDefined();
    if (!plan) throw Error("Missing required compiled plan");
    expect(scalarPlans.canExecuteScalarPlan(plan, registry)).toBe(true);
    const parameters = {...captured.capture, numberStart: 0, textStart: 0};
    expect(plan.execute(parameters, context)).toEqual(oracle);
    expect(evaluateScalarInstructions(plan.instruction, parameters, context)).toEqual(oracle);
  } finally {compiler.close();}
});

it.each([false, true])("publishes all scalar oracles with forced AST fallback=%s", async astOnly => {
  const disabled = astOnly ? vi.spyOn(scalarPlans, "scalarProgramTemplate").mockReturnValue(undefined) : undefined;
  const runtime = createWorkbookRuntime({rows: 80, cols: 12, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const cases = [...scalarCases, ...fallbackCases];
  try {
    expect(cases).toHaveLength(44);
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      ...sources, ...cases.map(([input], row) => ({row, col: 0, input})),
    ]})).status).toBe("committed");
    for (const [row, [formula, expected]] of cases.entries())
      expect(runtime.snapshot().cell(sheetId, {row, col: 0})?.value, formula).toEqual(typeof expected === "number" ? n(expected) : expected);
  } finally {runtime.dispose(); disabled?.mockRestore();}
});

it.each([false, true])("separates parenthesised templates in either entry order and in a loaded 64-cell block: reverse=%s", async reverse => {
  const cases = [{input: "=0.5-0.4-0.1", value: 0}, {input: "=(0.5-0.4-0.1)", value: -2.7755575615628914e-17}];
  if (reverse) cases.reverse();
  const noAst = vi.spyOn(storedPrograms, "createProgramMaterializer").mockReturnValue({
    read: () => {throw Error("Compiled workbook evaluation must not materialize an AST");}, clear: () => {},
  });
  const compiler = new FormulaProgramCompiler(registry);
  const runtime = createWorkbookRuntime({rows: 64, cols: 8}, () => {});
  try {
    const captures = cases.map(({input}) => compiler.compile(input.slice(1)));
    expect(captures).toHaveLength(2);
    expect(captures[0].capture.template).not.toBe(captures[1].capture.template);
    for (const capture of captures) expect(scalarPlans.scalarProgramTemplate(capture.capture.template)).toBeDefined();
    for (const [row, {input, value}] of cases.entries()) {
      expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col: 0, input}]})).status).toBe("committed");
      expect(runtime.snapshot().cell(sheetId, {row, col: 0})?.value).toEqual(n(value));
    }
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: Array.from({length: 62}, (_, index) =>
      ({row: index + 2, col: 0, input: cases[index % 2].input}))})).status).toBe("committed");
    const document = runtime.snapshot().document();
    expect(document.sheets[sheetId].cells).toHaveLength(64);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      for (let row = 0; row < 64; row++) {
        const {value} = cases[row < 2 ? row : (row - 2) % 2];
        expect(loaded.runtime.snapshot().cell(sheetId, {row, col: 0})?.value).toEqual(n(value));
      }
      expect(loaded.runtime.snapshot().document()).toEqual(document);
    } finally {loaded.runtime.dispose();}
  } finally {compiler.close(); runtime.dispose(); noAst.mockRestore();}
});

it.each(["1", "1*2"])("falls back if a cancelling flag contradicts the root instruction %s", formula => {
  const compiler = new FormulaProgramCompiler(registry), codec = new PackedGraphCodec<FormulaProgram>(false);
  try {
    const program = compiler.compile("1-2"), logical = codec.read(codec.packCaptured([program.capture]), 0, false);
    if (logical.kind !== "compiled") throw Error("Missing compiled formula");
    const ast = parse(tokenize(formula));
    const invalid = codec.capture({...logical, ast});
    expect(scalarPlans.scalarProgramTemplate(invalid.template)).toBeUndefined();
  } finally {compiler.close(); codec.close();}
});

it.each([false, true])("snaps lifted root elements and retains last-step zero operands: AST fallback=%s", async astOnly => {
  const disabled = astOnly ? vi.spyOn(scalarPlans, "scalarProgramTemplate").mockReturnValue(undefined) : undefined;
  const runtime = createWorkbookRuntime({rows: 16, cols: 8}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "={0.5;0.3}-{0.4;0.2}-0.1"},
      {row: 0, col: 1, input: "=D1:D2-E1:E2-{0.1;0}"},
      {row: 0, col: 3, input: "0.5"}, {row: 1, col: 3, input: "0.3"},
      {row: 0, col: 4, input: "0.4"}, {row: 1, col: 4, input: "=0.1+0.2"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, origin)?.spill).toEqual({kind: "anchor", height: 2, width: 1});
    expect([0, 1].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual([n(0), n(0)]);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.spill).toEqual({kind: "anchor", height: 2, width: 1});
    expect([0, 1].map(row => runtime.snapshot().cell(sheetId, {row, col: 1})?.value)).toEqual([n(0), n(-5.551115123125783e-17)]);
  } finally {runtime.dispose(); disabled?.mockRestore();}
});

it("keeps names consistent for values, reference consumers, CF and DV without leaking into LET or LAMBDA", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const range = {start: origin, end: origin};
  try {
    for (const [name, refersTo] of [["nz", "=0.5-0.4-0.1"], ["raw", "=(0.5-0.4-0.1)"], ["Residual", "=LAMBDA(x,x-0.4-0.1)"]])
      expect((await runtime.execute({kind: "name.setFormula", sheetId, name, refersTo, baseCell: origin})).status).toBe("committed");
    const cases = [["=nz", 0], ["=nz+0", 0], ["=SUM(nz)", 0], ["=-nz", 0],
      ["=raw", -2.7755575615628914e-17], ["=Residual(0.5)", -2.7755575615628914e-17],
      ["=LET(a,0.5,a-0.4-0.1)", -2.7755575615628914e-17],
      ["=Residual(0.5)+1E-20", -2.7745575615628914e-17],
      ["=LET(a,0.5,a-0.4-0.1)+1E-20", -2.7745575615628914e-17]] as const;
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [...cases.map(([input], row) => ({row, col: 1, input})), {row: 9, col: 1, input: "=OR(nz)"}]})).status).toBe("committed");
    expect(cases).toHaveLength(9);
    expect(runtime.snapshot().cell(sheetId, {row: 9, col: 1})?.value).toBe(false);
    for (const [row, [, expected]] of cases.entries()) expect(runtime.snapshot().cell(sheetId, {row, col: 1})?.value).toEqual(n(expected));
    for (const formula of ["=nz<0", "=SUM(nz)<0", "=OR(nz)"])
      expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range], condition: {type: "formula", formula}, format: {bold: true}}})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].conditionalFormats).toHaveLength(3);
    expect(runtime.snapshot().format(sheetId, origin).format?.bold).not.toBe(true);
    const resolvedNameRule = "=IFERROR(AND(nz=0,SUM(nz)=0,NOT(OR(nz))),FALSE)";
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range],
      condition: {type: "formula", formula: resolvedNameRule}, format: {underline: true}}})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].conditionalFormats).toHaveLength(4);
    expect(runtime.snapshot().format(sheetId, origin).format?.underline).toBe(true);
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range], allowBlank: false,
      invalidBehavior: "reject", condition: {kind: "customFormula", formula: resolvedNameRule, formulaAnchor: origin}}})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toHaveLength(1);
    expect((await runtime.execute({kind: "cells.edit", sheetId, ...origin, input: "7"})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, origin)?.value).toEqual(n(7));
    expect(runtime.snapshot().definedNameValue(getNamedRangeStorageKey("nz"), sheetId, origin)).toEqual({kind: "scalar", value: n(0)});
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range],
      condition: {type: "formula", formula: "=0.5-0.4-0.1"}, format: {italic: true}}})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].conditionalFormats).toHaveLength(5);
    expect(runtime.snapshot().format(sheetId, origin).format?.italic).toBe(true);
    const other = {row: 0, col: 2};
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: other, end: other}],
      allowBlank: false, invalidBehavior: "reject", condition: {kind: "customFormula", formula: "=0.5-0.4-0.1", formulaAnchor: other}}})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toHaveLength(2);
    expect((await runtime.execute({kind: "cells.edit", sheetId, ...other, input: "9"})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, other)?.value).toEqual(n(9));
  } finally {runtime.dispose();}
});

it("retains snapped values and dependant results through edits, undo and redo", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "0.4"}, {row: 0, col: 1, input: "=0.5-A1-0.1"}, {row: 0, col: 2, input: "=B1*1E18"},
    ]})).status).toBe("committed");
    const before = runtime.snapshot();
    expect([1, 2].map(col => before.cell(sheetId, {row: 0, col})?.value)).toEqual([n(0), n(0)]);
    const edit = await runtime.execute({kind: "cells.write", sheetId, writes: [{...origin, input: "0.3"}]});
    expect(edit.status).toBe("committed");
    if (edit.status !== "committed") throw Error("Missing history");
    expect([1, 2].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value)).toEqual([n(0.1), n(100000000000000000)]);
    const after = runtime.snapshot().document();
    expect((await runtime.restore(edit.commit.history, "undo")).status).toBe("committed");
    expect([1, 2].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value)).toEqual([n(0), n(0)]);
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(edit.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    const snapEdit = await runtime.execute({kind: "cells.write", sheetId, writes: [{...origin, input: "0.4"}]});
    expect(snapEdit.status).toBe("committed");
    if (snapEdit.status !== "committed") throw Error("Missing snapped history");
    expect((await runtime.restore(snapEdit.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    expect((await runtime.restore(snapEdit.commit.history, "redo")).status).toBe("committed");
    expect([1, 2].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value)).toEqual([n(0), n(0)]);
  } finally {runtime.dispose();}
});

it("keeps the root flag through uniform-tail lifting in the AST and compiled paths", () => {
  const compiler = new FormulaProgramCompiler(registry), formula = "D1:D8-E1:E8-0.1";
  const context: EvalContext = {clock: captureEvaluationClock(new Date("2026-12-16T12:00:00Z")), numeric: numberBackend,
    conversion: resolveValueConversion({locale: "en-US"}, numberBackend), currentSheet: "Sheet1", functionRegistry: registry,
    getCellValue: () => null, getRangeExtent: () => 1, resources: {reserveArray: () => {}, reserveTail: () => {}},
    getRangeValues: (_sheet, top, left, bottom) => Array.from({length: bottom - top + 1}, (_, index) =>
      [top + index > 1 ? null : left === 3 ? n(top + index === 0 ? 0.5 : 0.3) : n(top + index === 0 ? 0.4 : 0.2)])};
  try {
    const ast = parse(tokenize(formula)), captured = compiler.compile(formula);
    const plan = scalarPlans.scalarProgramTemplate(captured.capture.template);
    expect(plan).toBeDefined();
    if (!plan) throw Error("Missing range plan");
    expect(scalarPlans.canExecuteScalarPlan(plan, registry)).toBe(true);
    const expected = {height: 8, width: 1, values: [[n(0)], [n(0)], [n(-0.1)], [n(-0.1)], [n(-0.1)], [n(-0.1)], [n(-0.1)], [n(-0.1)]]};
    expect(evaluateFormulaRootResult(ast, context, true).value).toMatchObject(expected);
    expect(plan.execute({...captured.capture, numberStart: 0, textStart: 0}, context)).toMatchObject(expected);
  } finally {compiler.close();}
});

it("preserves errors and text coercion at cancelling roots", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: '="0.3"-(0.1+0.2)'}, {row: 1, col: 0, input: '="bad"-0.1'},
      {row: 2, col: 0, input: "=1/0-0.1"}, {row: 3, col: 0, input: "=0.1+#N/A"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, origin)?.value).toEqual(n(0));
    expect([1, 2, 3].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual([
      {kind: "error", type: "#VALUE!"}, {kind: "error", type: "#DIV/0!"}, {kind: "error", type: "#N/A"},
    ]);
  } finally {runtime.dispose();}
});

it("keeps cycle publication and recovers cancelling roots after breaking a cycle", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "=IFERROR(B1,0.5)-0.4-0.1"}, {row: 0, col: 1, input: "=A1"},
    ]})).status).toBe("committed");
    expect([0, 1].map(col => runtime.snapshot().cell(sheetId, {row: 0, col})?.value)).toEqual([
      {kind: "error", type: "#CYCLE!"}, {kind: "error", type: "#CYCLE!"},
    ]);
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "0.5"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, origin)?.value).toEqual(n(0));
  } finally {runtime.dispose();}
});

it.each([false, true])("snaps blank uniform tails in AST and compiled evaluation: compiled=%s", compiled => {
  const compiler = new FormulaProgramCompiler(registry), formula = "D1:D8-0.3+(0.1+0.2)";
  const context: EvalContext = {clock: captureEvaluationClock(new Date("2026-12-16T12:00:00Z")), numeric: numberBackend,
    conversion: resolveValueConversion({locale: "en-US"}, numberBackend), currentSheet: "Sheet1", functionRegistry: registry,
    getCellValue: () => null, getRangeExtent: () => 1, resources: {reserveArray: () => {}, reserveTail: () => {}},
    getRangeValues: (_sheet, top, _left, bottom) => Array.from({length: bottom - top + 1}, (_, index) =>
      [top + index === 0 ? n(0.5) : top + index === 1 ? n(0.3) : null])};
  try {
    const ast = parse(tokenize(formula)), captured = compiler.compile(formula);
    const plan = scalarPlans.scalarProgramTemplate(captured.capture.template);
    expect(plan).toBeDefined();
    if (!plan) throw Error("Missing uniform-tail plan");
    expect(scalarPlans.canExecuteScalarPlan(plan, registry)).toBe(true);
    const result = compiled ? plan.execute({...captured.capture, numberStart: 0, textStart: 0}, context)
      : evaluateFormulaRootResult(ast, context, true).value;
    expect(result).toMatchObject({height: 8, width: 1, values: [
      [n(0.5)], [n(0.30000000000000004)], [n(0)], [n(0)], [n(0)], [n(0)], [n(0)], [n(0)],
    ]});
    expect(uniformRows(result)).toEqual({start: 2, rows: [[n(0.5)], [n(0.30000000000000004)], [n(0)]]});
  } finally {compiler.close();}
});

it("publishes compiled range cancellation spills before and after reload without AST materialisation", async () => {
  const noAst = vi.spyOn(storedPrograms, "createProgramMaterializer").mockReturnValue({
    read: () => {throw Error("Compiled range evaluation must not materialize an AST");}, clear: () => {},
  });
  const compiler = new FormulaProgramCompiler(registry);
  const runtime = createWorkbookRuntime({rows: 16, cols: 8}, () => {});
  try {
    const formula = "=D1:D2-E1:E2-F1:F2", captured = compiler.compile(formula.slice(1));
    const plan = scalarPlans.scalarProgramTemplate(captured.capture.template);
    expect(plan).toBeDefined();
    if (!plan) throw Error("Missing compiled range plan");
    expect(scalarPlans.canExecuteScalarPlan(plan, registry)).toBe(true);
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {...origin, input: formula}, {row: 0, col: 3, input: "0.5"}, {row: 1, col: 3, input: "0.3"},
      {row: 0, col: 4, input: "0.4"}, {row: 1, col: 4, input: "=0.1+0.2"},
      {row: 0, col: 5, input: "0.1"}, {row: 1, col: 5, input: "0"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, origin)?.spill).toEqual({kind: "anchor", height: 2, width: 1});
    expect([0, 1].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual([n(0), n(-5.551115123125783e-17)]);
    const document = runtime.snapshot().document();
    expect(document.sheets[sheetId].cells).toHaveLength(7);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell(sheetId, origin)?.spill).toEqual({kind: "anchor", height: 2, width: 1});
      expect([0, 1].map(row => loaded.runtime.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual([n(0), n(-5.551115123125783e-17)]);
      expect(loaded.runtime.snapshot().document()).toEqual(document);
    } finally {loaded.runtime.dispose();}
  } finally {compiler.close(); runtime.dispose(); noAst.mockRestore();}
});

it("snaps dynamic and structured reference roots", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 3, input: "0.5"}, {row: 0, col: 4, input: "0.4"},
      {row: 0, col: 6, input: "Amount"}, {row: 1, col: 6, input: "0.5"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 6},
      end: {row: 1, col: 6}, hasHeaders: true})).status).toBe("committed");
    expect(Object.keys(runtime.snapshot().document().tables)).toEqual(["table-1"]);
    expect(runtime.snapshot().document().tables["table-1"]).toMatchObject({name: "Sales", range: {start: {row: 0, col: 6}, end: {row: 1, col: 6}}});
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {...origin, input: '=INDIRECT("D1")-E1-0.1'}, {row: 1, col: 0, input: "=OFFSET(D1,0,0)-E1-0.1"},
      {row: 2, col: 0, input: "=Sales[Amount]-E1-0.1"},
    ]})).status).toBe("committed");
    expect([0, 1, 2].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual([n(0), n(0), n(0)]);
  } finally {runtime.dispose();}
});
