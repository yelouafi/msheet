import {cancelsAtFormulaRoot} from "@msheet/formula/near-zero";
import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import {expect, it, vi} from "vitest";
import * as language from "@msheet/formula-language";
import {parse} from "@msheet/formula/parser";
import {tokenize} from "@msheet/formula/tokenizer";
import {evaluate} from "@msheet/formula/evaluator";
import {numberBackend} from "@msheet/core/numeric";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {FormulaProgramCompiler} from "../internal/formula-program-compiler";
import {StoredProgramCodec, evaluateStoredScalarProgram, materializeStoredProgram, readStoredProgramReferences} from "../internal/stored-formula-program";
import type {FormulaProgram} from "../model/formula-program";
import {collectFormulaDependencies} from "../features/formula-order";
import {createFormulaEnvironment} from "../formula-environment";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import {PackedGraphCodec} from "../internal/packed-graph";
import {createArrayValue} from "@msheet/formula/reference-value";
import {defineVectorizedFormulaFunction} from "@msheet/formula/function-runner";
import type {CellValue} from "@msheet/core/types";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula/function-registry";

const registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS);
function logical(expression: string): FormulaProgram {
  try {const ast = parse(tokenize(expression), {functionRegistry: registry}); return {kind: "compiled", ast, cancelsAtRoot: cancelsAtFormulaRoot(ast), ...collectFormulaDependencies(ast)};}
  catch (error) {return {kind: "invalid", message: error instanceof Error ? error.message : "Invalid formula."};}
}
function finish<T>(plan: Generator<void, T>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}

it("binds parser-exact literals, positions, anchors, qualification and reference equality shapes", () => {
  const compiler = new FormulaProgramCompiler(registry), codec = new StoredProgramCodec();
  const expressions = ["1+A1", "8+Z9", "(A1)+A1", "(Z9)+Z9", "(A1)+B1", "(Z9)+Y9", "A1+$A$1", "B2+$B$2",
    "A1+$B$2", "B2+$B$2", "01.00+AA10", "99.99+ZZ99", "'A B'!$A1+C$2", "'A B'!$Z9+Y$8",
    "'A''B'!A1+'A''B'!B1", '"a\\b"&"cd"', '"c\\d"&"ef"', '""&"a"', '""&"b"', "TRUE=FALSE", "FALSE=TRUE",
    "#REF!+A1", "#DIV/0!+A1", "-A1%+2^3^4", "-Z9%+7^8^9", " (( A1 )) + ( 01.0 ) ", " (( Z9 )) + ( 99.9 ) ",
    "A1!B1", "A0+1e999", "Z0+2e999", "A1+A1+B1", "B2+C2+B2", "Sheet1!A1+Sheet1!A1", "Sheet1!B2+Sheet1!B2"];
  expect(expressions).toHaveLength(34);
  for (const expression of expressions) {
    const captured = compiler.compile(expression), root = codec.capturePrepared(captured), expected = logical(expression);
    codec.pack([root]);
    expect(materializeStoredProgram(root), expression).toEqual(expected);
    if (expected.kind === "compiled") expect(readStoredProgramReferences(root), expression).toEqual({kind: "compiled",
      references: expected.references, names: expected.names, structuredReferences: expected.structuredReferences});
  }
  compiler.close(); codec.close();
});

it("parses a matching scalar layout once and evicts the least recently used layout at 129", () => {
  const compiler = new FormulaProgramCompiler(registry), parsed = vi.spyOn(language, "parse");
  try {
    const first = compiler.compile("A1+1");
    const second = compiler.compile("Z9+8");
    expect(second.capture.template).toBe(first.capture.template);
    expect(parsed).toHaveBeenCalledTimes(1);
    for (let index = 1; index < 128; index++) compiler.compile(`${" ".repeat(index)}A1+1`);
    expect(parsed).toHaveBeenCalledTimes(128);
    compiler.compile("B2+2"); // Refresh the first layout.
    compiler.compile(`${" ".repeat(128)}A1+1`);
    expect(parsed).toHaveBeenCalledTimes(129);
    compiler.compile("C3+3");
    expect(parsed).toHaveBeenCalledTimes(129);
    compiler.compile(" A1+1");
    expect(parsed).toHaveBeenCalledTimes(130);
    compiler.close(); compiler.compile("D4+4");
    expect(parsed).toHaveBeenCalledTimes(131);
  } finally {parsed.mockRestore(); compiler.close();}
});

it("keeps unsupported programs and exact invalid diagnostics on the existing parser path", () => {
  const compiler = new FormulaProgramCompiler(registry), codec = new StoredProgramCodec();
  const expressions = ["SUM(A1:A3)", "IF(A1,SUM(B1:B2),C1)", "A1:INDEX(B1:B2,1)", "ROUND(A1,)", "Rate+A1", "Sales[Amount]", "{1,2;3,4}", "LAMBDA(x,x+1)(2)",
    "A1+", "A1 B1", '"unterminated', "A1!+", "()", "A1,A2"];
  expect(expressions).toHaveLength(14);
  for (const expression of expressions) {
    const root = codec.capturePrepared(compiler.compile(expression)); codec.pack([root]);
    expect(materializeStoredProgram(root), expression).toEqual(logical(expression));
    expect(evaluateStoredScalarProgram(root, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, getCellValue: () => null, getRangeValues: () => []})).toBeUndefined();
  }
  compiler.close(); codec.close();
});

it("compiles mixed vectorized calls with interpreter-identical results and ordered observations", () => {
  const compiler = new FormulaProgramCompiler(registry), codec = new StoredProgramCodec();
  const n = (value: number) => numberBackend.fromNumber(value);
  const array = createArrayValue({height: 2, width: 1, values: [[true], [false]]});
  const numericArray = createArrayValue({height: 2, width: 1, values: [[n(-2)], [n(4)]]});
  const cases: readonly [string, Record<string, CellValue>][] = [
    ["IF(A1>0,B1+C1,D1*2)", {"0:0": n(1), "0:1": n(3), "0:2": n(4), "0:3": n(5)}],
    ["IF(A1>0,B1+C1,D1*2)", {"0:0": n(-1), "0:1": n(3), "0:2": n(4), "0:3": n(5)}],
    ["1+IF(A1,B1,C1)", {"0:0": false, "0:1": n(2), "0:2": n(7)}],
    ["IF(A1,IF(B1,C1,D1),E1)", {"0:0": true, "0:1": false, "0:2": n(3), "0:3": n(4), "0:4": n(5)}],
    ["IF(A1,B1)", {"0:0": false, "0:1": n(5)}],
    ["IF(A1,IF(B1,C1,D1),E1)", {"0:0": false, "0:1": true, "0:2": n(3), "0:3": n(4), "0:4": n(5)}],
    ["IF(A1)", {"0:0": true}],
    ["IF(A1,B1,C1)", {"0:0": array as unknown as CellValue, "0:1": n(2), "0:2": n(3)}],
    ["IF(A1,B1,C1)", {"0:0": n(1), "0:1": n(2), "0:2": n(3)}],
    ["ABS(A1)", {"0:0": n(-4)}],
    ["ABS(A1)", {"0:0": numericArray as unknown as CellValue}],
    ["ROUND(A1)", {"0:0": n(1.49)}],
    ["ROUND(A1,1)", {"0:0": n(1.49)}],
    ["ROUND(A1,B1)", {"0:0": new SpreadsheetError(ErrorType.REF), "0:1": n(1)}],
    ["ABS(A1,B1)", {"0:0": n(2), "0:1": n(3)}],
    ["1+ABS(IF(A1,B1,C1))", {"0:0": true, "0:1": n(-2), "0:2": n(-3)}],
    ["IF(A1,ROUND(B1),ABS(C1))", {"0:0": false, "0:1": n(2.4), "0:2": n(-7)}],
    ["ROUND(ABS(A1),1)", {"0:0": n(-2.49)}],
    ["SQRT(A1)", {"0:0": "9"}],
    ["SQRT(A1)", {"0:0": n(-1)}],
    ["MOD(A1,B1)", {"0:0": n(-3), "0:1": n(2)}],
    ["MOD(A1,B1)", {"0:0": n(3), "0:1": n(0)}],
    ["MOD(A1,B1)", {"0:0": new SpreadsheetError(ErrorType.REF), "0:1": n(2)}],
    ["LEN(A1)", {"0:0": "😀"}],
    ["LEN(A1)", {"0:0": n(123)}],
    ["ISNUMBER(1/0)", {}],
    ["ISNUMBER(A1)", {"0:0": new SpreadsheetError(ErrorType.REF)}],
    ["IF(A1,MOD(B1,C1),LEN(D1))", {"0:0": false, "0:1": n(-3), "0:2": n(2), "0:3": "😀"}],
    ["ACOS(A1)", {"0:0": n(0.5)}],
    ["PI()+POWER(A1,2)", {"0:0": n(3)}],
    ["LEFT(A1,2)&UPPER(B1)", {"0:0": "abcd", "0:1": "ef"}],
    ["ISERROR(A1)", {"0:0": new SpreadsheetError(ErrorType.DIV0)}],
    ["DATE(2024,1,2)+WEEKDAY(A1,2)", {"0:0": n(45000)}],
    ["PV(0,10,-100)", {}],
    ["PMT(0.1,1,110,,1)", {}],
    ["RATE(10,-100,1000,,,0.1)", {}],
    ["NORM.S.DIST(1.333333,TRUE)", {}],
    ["IF(A1,LEFT(B1,2),PMT(0.1,1,110,,1))", {"0:0": true, "0:1": "hello"}],
  ];
  for (const [expression, values] of cases) {
    const read = (events: string[]) => {
      const tracked = Object.freeze(Object.assign(Object.create(null), registry, {
        getFunctionDefinition: (id: string) => {events.push(`function:${id}`); return registry.getFunctionDefinition(id);},
      })) as FormulaFunctionRegistryReadView;
      return {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, functionRegistry: tracked,
        getCellValue: (_sheet: string, row: number, col: number) => {
          events.push(`read:${row}:${col}`);
          return values[`${row}:${col}`] ?? null;
        }, getRangeValues: () => [], resources: {step: () => {events.push("step");},
          reserveArray: (height: number, width: number) => {events.push(`array:${height}:${width}`);}}};
    };
    const root = codec.capturePrepared(compiler.compile(expression));
    const expectedEvents: string[] = [], actualEvents: string[] = [];
    const expected = evaluate(parse(tokenize(expression), {functionRegistry: registry}), read(expectedEvents));
    const actual = evaluateStoredScalarProgram(root, read(actualEvents), registry);
    expect(actual, expression).toBeDefined();
    expect(actual, expression).toEqual(expected);
    expect(actualEvents, expression).toEqual(expectedEvents);
    if (expression === "IF(A1,IF(B1,C1,D1),E1)" && values["0:0"] === false)
      expect(actualEvents.filter(event => event === "function:if")).toHaveLength(1);
    if (expression === "IF(A1,ROUND(B1),ABS(C1))")
      expect(actualEvents.filter(event => event.startsWith("function:"))).toEqual(["function:if", "function:abs"]);
    if (expression === "ABS(A1,B1)") expect(actualEvents.filter(event => event.startsWith("read:"))).toEqual([]);
    if (expression === "ROUND(A1,B1)" && values["0:0"] instanceof SpreadsheetError)
      expect(actualEvents.filter(event => event.startsWith("read:"))).toEqual(["read:0:0", "read:0:1"]);
    if (expression === "MOD(A1,B1)") expect(actualEvents.filter(event => event.startsWith("read:"))).toEqual(["read:0:0", "read:0:1"]);
    if (expression === "ISNUMBER(1/0)" || expression === "ISNUMBER(A1)") expect(actual).toBe(false);
    if (expression === "SQRT(A1)" && values["0:0"] === "9") expect(actual).toEqual(n(3));
    if (expression === "SQRT(A1)" && values["0:0"] !== "9") expect(actual).toMatchObject({type: ErrorType.NUM});
    if (expression === "LEN(A1)" && values["0:0"] === "😀") expect(actual).toEqual(n(1));
    if (expression === "LEN(A1)" && values["0:0"] !== "😀") expect(actual).toEqual(n(3));
  }
  compiler.close(); codec.close();
});

it("compiles a newly defined vectorized function and charges only evaluated omitted arguments", () => {
  const definition = defineVectorizedFormulaFunction({id: "newvec", canonicalName: "NEWVEC", category: "test",
    signature: {allowOmittedArguments: true, parameters: [{id: "first"}, {id: "middle", optional: true}, {id: "last"}]},
    parameters: [{kind: "approx-number"}, {kind: "approx-number", optional: true, defaultValue: 10}, {kind: "approx-number"}]},
  ([first, middle, last], ctx) => ctx.numeric.fromNumber((first as number) + (middle as number) + (last as number)));
  const local = createFormulaEnvironment([{functions: [definition]}]);
  const compiler = new FormulaProgramCompiler(local), codec = new StoredProgramCodec();
  try {
    const firstCapture = compiler.compile("NEWVEC(A1,,B1)");
    const shiftedCapture = compiler.compile("NEWVEC(C3,,D3)");
    expect(shiftedCapture.capture.template).toBe(firstCapture.capture.template);
    for (const expression of ["NEWVEC(A1,,B1)", "NEWVEC(C3,,D3)", "NEWVEC(A1,2,B1)"]) {
      const root = codec.capturePrepared(expression === "NEWVEC(A1,,B1)" ? firstCapture
        : expression === "NEWVEC(C3,,D3)" ? shiftedCapture : compiler.compile(expression));
      const run = (events: string[]) => ({clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, functionRegistry: local,
        getCellValue: (_sheet: string, row: number, col: number) => {events.push(`read:${row}:${col}`); return numberBackend.fromNumber(col + 2);},
        getRangeValues: () => [], resources: {step: () => {events.push("step");}}});
      const expectedEvents: string[] = [], actualEvents: string[] = [];
      const expected = evaluate(parse(tokenize(expression), {functionRegistry: local}), run(expectedEvents));
      const actual = evaluateStoredScalarProgram(root, run(actualEvents), local);
      expect(actual, expression).toBeDefined();
      expect(actual, expression).toEqual(expected);
      expect(actualEvents, expression).toEqual(expectedEvents);
      if (expression === "NEWVEC(A1,,B1)") {
        expect(actual).toEqual(numberBackend.fromNumber(15));
        expect(actualEvents.filter(event => event.startsWith("read:"))).toEqual(["read:0:0", "read:0:1"]);
      }
      if (expression === "NEWVEC(C3,,D3)") {
        expect(actual).toEqual(numberBackend.fromNumber(19));
        expect(actualEvents.filter(event => event.startsWith("read:"))).toEqual(["read:2:2", "read:2:3"]);
      }
    }
    const required = defineVectorizedFormulaFunction({id: "newreq", canonicalName: "NEWREQ", category: "test",
      signature: {allowOmittedArguments: true, parameters: [{id: "first"}, {id: "middle"}, {id: "last"}]},
      parameters: [{kind: "approx-number"}, {kind: "approx-number"}, {kind: "approx-number"}]},
    ([first, middle, last], ctx) => ctx.numeric.fromNumber((first as number) + (middle as number) + (last as number)));
    const requiredRegistry = createFormulaEnvironment([{functions: [required]}]);
    const requiredCompiler = new FormulaProgramCompiler(requiredRegistry);
    try {
      const expression = "NEWREQ(A1,,B1)", root = codec.capturePrepared(requiredCompiler.compile(expression));
      const run = (events: string[]) => ({clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, functionRegistry: requiredRegistry,
        getCellValue: (_sheet: string, row: number, col: number) => {events.push(`read:${row}:${col}`); return numberBackend.fromNumber(col + 2);},
        getRangeValues: () => [], resources: {step: () => {events.push("step");}}});
      const expectedEvents: string[] = [], actualEvents: string[] = [];
      const expected = evaluate(parse(tokenize(expression), {functionRegistry: requiredRegistry}), run(expectedEvents));
      const actual = evaluateStoredScalarProgram(root, run(actualEvents), requiredRegistry);
      expect(actual).toBeDefined();
      expect(actual).toEqual(expected);
      expect(actual).toMatchObject({type: ErrorType.VALUE});
      expect(actualEvents).toEqual(expectedEvents);
      expect(actualEvents.filter(event => event.startsWith("read:"))).toEqual(["read:0:0", "read:0:1"]);
    } finally {requiredCompiler.close();}
    const overridden = createFormulaEnvironment([{functions: [{...definition, impl: () => numberBackend.fromNumber(99)}]}]);
    const overriddenCompiler = new FormulaProgramCompiler(overridden);
    const stale = codec.capturePrepared(overriddenCompiler.compile("NEWVEC(A1,,B1)"));
    const events: string[] = [];
    expect(evaluateStoredScalarProgram(stale, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, functionRegistry: overridden,
      getCellValue: () => {events.push("read"); return numberBackend.fromNumber(2);}, getRangeValues: () => [],
      resources: {step: () => {events.push("step");}}}, overridden)).toBeUndefined();
    expect(events).toEqual([]);
    overriddenCompiler.close();
  } finally {compiler.close(); codec.close();}
});

it("matches mixed calls at node and array limits without replaying reads", () => {
  const compiler = new FormulaProgramCompiler(registry), codec = new StoredProgramCodec();
  const array = createArrayValue({height: 2, width: 1,
    values: [[numberBackend.fromNumber(-2)], [numberBackend.fromNumber(4)]]});
  try {
    for (const expression of ["IF(A1,IF(B1,C1+1,D1),E1)", "ROUND(ABS(A1),B1)", "IF(A1,ROUND(ABS(B1),1),ABS(C1))", "ABS(A1)",
      "IF(A1,MOD(B1,C1),LEN(D1))", "SQRT(A1)", "ISNUMBER(A1)"])
      for (let limit = 1; limit <= 10; limit++) {
      const root = codec.capturePrepared(compiler.compile(expression));
      const ast = parse(tokenize(expression), {functionRegistry: registry});
      const run = (events: string[]) => {
        let steps = 0;
        return {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, functionRegistry: registry,
          getCellValue: (_sheet: string, row: number, col: number) => {
            events.push(`read:${row}:${col}`);
            return expression === "ABS(A1)" ? array as unknown as CellValue : numberBackend.fromNumber(col < 2 ? 1 : 3);
          }, getRangeValues: () => [], resources: {step: () => {
            events.push("step"); if (++steps === limit) throw Error("node limit");
          }, reserveArray: (height: number, width: number) => {
            events.push(`array:${height}:${width}`); if (limit === 10) throw Error("array limit");
          }}};
      };
      const expectedEvents: string[] = [], actualEvents: string[] = [];
      const expected = evaluate(ast, run(expectedEvents));
      const actual = evaluateStoredScalarProgram(root, run(actualEvents), registry);
      expect(actual, `${expression}, limit ${limit}`).toEqual(expected);
      expect(actualEvents, `${expression}, limit ${limit}`).toEqual(expectedEvents);
    }
  } finally {compiler.close(); codec.close();}
});

it("preflights every IF before a read, keeps unsupported descendants on fallback, and binds each cell's channels", () => {
  const compiler = new FormulaProgramCompiler(registry), codec = new StoredProgramCodec(), parsed = vi.spyOn(language, "parse");
  try {
    const firstCaptured = compiler.compile("IF(A1>0,B1+2,C1)");
    const secondCaptured = compiler.compile("IF(D4>0,E4+9,F4)");
    expect(firstCaptured.kind).toBe("compiled");
    expect(secondCaptured.capture.template).toBe(firstCaptured.capture.template);
    const first = codec.capturePrepared(firstCaptured), second = codec.capturePrepared(secondCaptured);
    expect(parsed).toHaveBeenCalledTimes(1);
    const reads: string[] = [], charges: string[] = [];
    const ctx = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, functionRegistry: registry,
      getCellValue: (_sheet: string, row: number, col: number) => {reads.push(`${row}:${col}`); return numberBackend.fromNumber(col === 0 || col === 3 ? 1 : 4);},
      getRangeValues: () => [], resources: {step: () => {charges.push("step");}}};
    expect(evaluateStoredScalarProgram(first, ctx, registry)).toEqual(numberBackend.fromNumber(6));
    expect(reads).toEqual(["0:0", "0:1"]);
    reads.length = 0;
    expect(evaluateStoredScalarProgram(second, ctx, registry)).toEqual(numberBackend.fromNumber(13));
    expect(reads).toEqual(["3:3", "3:4"]);
    reads.length = 0;
    const unsupported = codec.capturePrepared(compiler.compile("IF(A1,SUM(B1:B2),C1)"));
    expect(evaluateStoredScalarProgram(unsupported, ctx, registry)).toBeUndefined();
    expect(reads).toEqual([]);
    charges.length = 0;
    for (const expression of ["IF(A1,SUM(B1),LEN(C1))", "A1:INDEX(B1:B2,1)"]) {
      const unsupportedMixed = codec.capturePrepared(compiler.compile(expression));
      expect(evaluateStoredScalarProgram(unsupportedMixed, ctx, registry), expression).toBeUndefined();
      expect(reads, expression).toEqual([]);
      expect(charges, expression).toEqual([]);
    }
    const nested = codec.capturePrepared(compiler.compile("IF(A1,IF(B1,C1,D1),E1)"));
    const definition = registry.getFunctionDefinition("if");
    if (!definition) throw Error("Missing IF");
    const customRegistry = Object.assign(Object.create(null), registry, {
      getFunctionDefinition: (id: string) => id === "if"
        ? {...definition, compiledCall: undefined} : registry.getFunctionDefinition(id),
    }) as FormulaFunctionRegistryReadView;
    expect(evaluateStoredScalarProgram(nested, ctx, customRegistry)).toBeUndefined();
    expect(reads).toEqual([]);
    const mixed = codec.capturePrepared(compiler.compile("IF(A1,ABS(B1),ROUND(C1))"));
    const abs = registry.getFunctionDefinition("abs"), round = registry.getFunctionDefinition("round");
    if (!abs?.compiledCall || !round?.compiledCall) throw Error("Missing eager executable calls");
    const customAbs = Object.assign(Object.create(null), registry, {
      getFunctionDefinition: (id: string) => id === "abs"
        ? {...abs, compiledCall: undefined} : registry.getFunctionDefinition(id),
    }) as FormulaFunctionRegistryReadView;
    expect(evaluateStoredScalarProgram(mixed, ctx, customAbs)).toBeUndefined();
    expect(reads).toEqual([]);
    const beforeMath = parsed.mock.calls.length;
    const firstMath = compiler.compile("ROUND(ABS(A1),1)"), secondMath = compiler.compile("ROUND(ABS(D4),9)");
    expect(secondMath.capture.template).toBe(firstMath.capture.template);
    expect(parsed.mock.calls.length - beforeMath).toBe(1);
    expect(evaluateStoredScalarProgram(codec.capturePrepared(firstMath), ctx, registry)).toEqual(numberBackend.fromNumber(1));
    expect(evaluateStoredScalarProgram(codec.capturePrepared(secondMath), ctx, registry)).toEqual(numberBackend.fromNumber(1));
  } finally {parsed.mockRestore(); compiler.close(); codec.close();}
});

it("shares only layouts with the same reference equality groups, qualification and literal widths", () => {
  const compiler = new FormulaProgramCompiler(registry), codec = new StoredProgramCodec(), parsed = vi.spyOn(language, "parse");
  try {
    const pairs = [["A1+$A$1", "B2+$B$2"], ["A1+$B$2", "C3+$D$4"],
      ["Sheet1!A1+A1", "Sheet1!B2+B2"], ['"a\\b"&A1', '"c\\d"&B2']];
    expect(pairs).toHaveLength(4);
    for (const [first, second] of pairs) {
      const before = parsed.mock.calls.length;
      compiler.compile(first); const root = codec.capturePrepared(compiler.compile(second)); codec.pack([root]);
      expect(parsed.mock.calls.length - before).toBe(1);
      expect(materializeStoredProgram(root)).toEqual(logical(second));
    }
    // The distinct-coordinate group is already cached; changed fixed sheet
    // spelling and source width must still use the parser again.
    const before = parsed.mock.calls.length;
    const distinct = codec.capturePrepared(compiler.compile("A1+$B$1")); codec.pack([distinct]);
    expect(parsed.mock.calls.length).toBe(before);
    expect(materializeStoredProgram(distinct)).toEqual(logical("A1+$B$1"));
    compiler.compile("Sheet2!A1+A1"); compiler.compile('"ab"&A1');
    expect(parsed.mock.calls.length - before).toBe(2);
    const root = codec.capturePrepared(compiler.compile("Z9+8")); codec.pack([root]);
    expect(readStoredProgramReferences(root)).toEqual({kind: "compiled", references: [{sheet: null, top: 8, bottom: 8, left: 25, right: 25}], names: [], structuredReferences: []});
    expect(evaluateStoredScalarProgram(root, {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, getRangeValues: () => [],
      getCellValue: (sheet, row, col) => {expect([sheet, row, col]).toEqual(["S", 8, 25]); return numberBackend.fromNumber(10);}})).toEqual({kind: "number", value: 18});
  } finally {parsed.mockRestore(); compiler.close(); codec.close();}
});

it("executes direct ranges through captured and packed plans with interpreter-identical references, reads and charges", () => {
  const compiler = new FormulaProgramCompiler(registry), codec = new StoredProgramCodec(), parsed = vi.spyOn(language, "parse");
  const expressions = ["A1:B2", "C3:A1", "A3:C1", "'Other Sheet'!$C$3:$A$1", "LEN(A1:B2)", "LEN(C3:D4)",
    "A1:B2+C1",
    "IF(D1,LEN(A1:B2),ABS(C1))", "IF(D1,A1:B2,A1:B2)", "LEN(A0:B2)"];
  try {
    for (const expression of expressions) {
      const before = parsed.mock.calls.length;
      const captured = compiler.compile(expression), shifted = compiler.compile(expression);
      expect(parsed.mock.calls.length - before, expression).toBe(2);
      for (const packed of [false, true]) {
        const root = packed ? (() => {
          const builder = codec.createInitialBuilder(); builder.setCaptured(0, 0, shifted);
          const cell = readStoredCell(finish(builder.planFinish()), 0, 0);
          if (!cell.present) throw Error("Missing packed range program");
          return cell.value;
        })() : codec.capturePrepared(captured);
        const expected = logical(expression);
        expect(materializeStoredProgram(root), expression).toEqual(expected);
        if (expected.kind !== "compiled") throw Error(`Invalid test formula: ${expression}`);
        expect(readStoredProgramReferences(root), expression).toEqual({kind: "compiled", references: expected.references,
          names: expected.names, structuredReferences: expected.structuredReferences});
        const events = (active: boolean) => {
          const observed: string[] = [];
          const context = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, functionRegistry: registry,
            getCellValue: (sheet: string, row: number, col: number) => {
              observed.push(`cell:${sheet}:${row}:${col}`);
              return col === 3 ? active : numberBackend.fromNumber(row + col + 1);
            },
            getRangeValues: (sheet: string, top: number, left: number, bottom: number, right: number) => {
              observed.push(`range:${sheet}:${top}:${left}:${bottom}:${right}`);
              return Array.from({length: bottom - top + 1}, (_, row) => Array.from({length: right - left + 1}, (_, col) =>
                numberBackend.fromNumber(top + row + left + col + 1)));
            }, resources: {step: () => {observed.push("step");},
              reserveArray: (height: number, width: number) => {observed.push(`array:${height}:${width}`);}}};
          return {observed, context};
        };
        for (const active of [false, true]) {
          const expectedRun = events(active), actualRun = events(active);
          const result = evaluate(expected.ast, expectedRun.context);
          const decode = vi.spyOn(PackedGraphCodec.prototype, "read").mockImplementation(() => {throw Error("Expanded AST");});
          let actual;
          try {actual = evaluateStoredScalarProgram(root, actualRun.context, registry);} finally {decode.mockRestore();}
          expect(actual, `${expression}/${packed}/${active}`).toBeDefined();
          expect(actual, `${expression}/${packed}/${active}`).toEqual(result);
          expect(actualRun.observed, `${expression}/${packed}/${active}`).toEqual(expectedRun.observed);
          if (expression === "A1:B2") expect(actual).toEqual({kind: "reference", sheet: "S", startRow: 0, startCol: 0,
            height: 2, width: 2, values: [[numberBackend.fromNumber(1), numberBackend.fromNumber(2)],
              [numberBackend.fromNumber(2), numberBackend.fromNumber(3)]]});
          if (expression === "LEN(A0:B2)") expect(actual).toMatchObject({type: ErrorType.REF});
          if (expression === "IF(D1,LEN(A1:B2),ABS(C1))" && !active)
            expect(actualRun.observed.some(event => event.startsWith("range:"))).toBe(false);
        }
      }
    }
  } finally {parsed.mockRestore(); compiler.close(); codec.close();}
});

it("preserves range node and array limit outcomes without replaying reads", () => {
  const compiler = new FormulaProgramCompiler(registry), codec = new StoredProgramCodec();
  try {
    for (const expression of ["LEN(A1:B2)", "IF(D1,LEN(A1:B2),ABS(C1))"])
      for (const active of [false, true])
        for (let limit = 1; limit <= 8; limit++) {
          const root = codec.capturePrepared(compiler.compile(expression)); codec.pack([root]);
          const run = (events: string[]) => {
            let steps = 0;
            return {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, functionRegistry: registry,
              getCellValue: (_sheet: string, _row: number, col: number) => {
                events.push(`cell:${col}`); return col === 3 ? active : numberBackend.fromNumber(2);
              }, getRangeValues: (_sheet: string, top: number, left: number, bottom: number, right: number) => {
                events.push(`range:${top}:${left}:${bottom}:${right}`);
                return [[numberBackend.fromNumber(1), numberBackend.fromNumber(2)],
                  [numberBackend.fromNumber(3), numberBackend.fromNumber(4)]];
              }, resources: {step: () => {events.push("step"); if (++steps === limit) throw Error("node limit");},
                reserveArray: (height: number, width: number) => {
                  events.push(`array:${height}:${width}`); if (limit === 8) throw Error("array limit");
                }}};
          };
          const expectedEvents: string[] = [], actualEvents: string[] = [];
          const expected = evaluate(parse(tokenize(expression), {functionRegistry: registry}), run(expectedEvents));
          const actual = evaluateStoredScalarProgram(root, run(actualEvents), registry);
          expect(actual, `${expression}/${active}/${limit}`).toEqual(expected);
          expect(actualEvents, `${expression}/${active}/${limit}`).toEqual(expectedEvents);
        }
  } finally {compiler.close(); codec.close();}
});

it("executes captured and mixed-block programs without decoding ASTs and preserves held roots through edits", () => {
  const compiler = new FormulaProgramCompiler(registry), codec = new StoredProgramCodec(), builder = codec.createInitialBuilder();
  for (let row = 0; row < 65; row++) builder.setCaptured(row, 0, compiler.compile(`A${row + 1}+01.00`));
  builder.setCaptured(32, 0, compiler.compile("SUM(A1:A3)"));
  const cells = finish(builder.planFinish()), held = readStoredCell(cells, 31, 0);
  if (!held.present) throw Error("Missing held program");
  const ctx = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend), currentSheet: "S", numeric: numberBackend, getCellValue: (_sheet: string, row: number) => numberBackend.fromNumber(row + 10), getRangeValues: () => []};
  const decode = vi.spyOn(PackedGraphCodec.prototype, "read").mockImplementation(() => {throw Error("Expanded AST");});
  try {
    for (const row of [0, 31, 63, 64]) {
      const root = readStoredCell(cells, row, 0); if (!root.present) throw Error("Missing scalar program");
      expect(evaluateStoredScalarProgram(root.value, ctx)).toEqual({kind: "number", value: row + 11});
    }
    const captured = codec.capturePrepared(compiler.compile("A1+02.00"));
    expect(evaluateStoredScalarProgram(captured, ctx)).toEqual({kind: "number", value: 12});
  } finally {decode.mockRestore();}
  const editor = new CellEditor(cells, codec); editor.set(31, 0, codec.capturePrepared(compiler.compile("A32+02.00")));
  const next = finish(editor.planFinishCells()), updated = readStoredCell(next, 31, 0);
  if (!updated.present) throw Error("Missing changed program");
  compiler.close(); codec.close();
  expect(evaluateStoredScalarProgram(held.value, ctx)).toEqual({kind: "number", value: 42});
  expect(evaluateStoredScalarProgram(updated.value, ctx)).toEqual({kind: "number", value: 43});
  expect(materializeStoredProgram(held.value)).toEqual(logical("A32+01.00"));
  const expected = logical("A32+02.00");
  if (expected.kind !== "compiled" || !expected.ast) throw Error("Missing expected expression");
  expect(materializeStoredProgram(updated.value)).toEqual(expected);
  expect(evaluate(expected.ast, ctx)).toEqual({kind: "number", value: 43});
});

it("materializes source-exact string spans when template literals have different decoded widths", () => {
  const compiler = new FormulaProgramCompiler(registry), codec = new StoredProgramCodec();
  try {
    const first = codec.capturePrepared(compiler.compile('"a""b"&"c\\d"'));
    const second = codec.capturePrepared(compiler.compile('"abcd"&"e\\f"'));
    codec.pack([first, second]);
    expect(materializeStoredProgram(first)).toMatchObject({kind: "compiled", references: [], names: [], structuredReferences: [],
      ast: {type: "binaryOp", op: "&", span: {start: 0, end: 12},
        left: {type: "string", value: 'a"b', span: {start: 0, end: 6}},
        right: {type: "string", value: 'c\\d', span: {start: 7, end: 12}}}});
    expect(materializeStoredProgram(second)).toMatchObject({kind: "compiled", references: [], names: [], structuredReferences: [],
      ast: {type: "binaryOp", op: "&", span: {start: 0, end: 12},
        left: {type: "string", value: 'abcd', span: {start: 0, end: 6}},
        right: {type: "string", value: 'e\\f', span: {start: 7, end: 12}}}});
  } finally {compiler.close(); codec.close();}
});

it("keeps distinct source spans for equal decoded string widths after packing", () => {
  const compiler = new FormulaProgramCompiler(registry), codec = new StoredProgramCodec();
  try {
    const first = codec.capturePrepared(compiler.compile('"a""b" &1'));
    const second = codec.capturePrepared(compiler.compile('"abc"  &2'));
    codec.pack([first, second]);
    expect(materializeStoredProgram(first)).toMatchObject({kind: "compiled", references: [], names: [], structuredReferences: [],
      ast: {type: "binaryOp", op: "&", span: {start: 0, end: 9},
        left: {type: "string", value: 'a"b', span: {start: 0, end: 6}},
        right: {type: "number", literal: "1", span: {start: 8, end: 9}}}});
    expect(materializeStoredProgram(second)).toMatchObject({kind: "compiled", references: [], names: [], structuredReferences: [],
      ast: {type: "binaryOp", op: "&", span: {start: 0, end: 9},
        left: {type: "string", value: "abc", span: {start: 0, end: 5}},
        right: {type: "number", literal: "2", span: {start: 8, end: 9}}}});
  } finally {compiler.close(); codec.close();}
});
