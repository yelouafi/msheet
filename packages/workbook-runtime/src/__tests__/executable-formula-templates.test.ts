import {expect, it, vi} from "vitest";
import * as language from "@msheet/formula-language";
import {parse} from "@msheet/formula/parser";
import {tokenize} from "@msheet/formula/tokenizer";
import {evaluate} from "@msheet/formula/evaluator";
import {numberBackend} from "@msheet/core/numeric";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {FormulaProgramCompiler} from "../internal/formula-program-compiler";
import {StoredProgramCodec, evaluateStoredScalarProgram, materializeStoredProgram, readStoredProgramReferences} from "../internal/stored-formula-program";
import type {FormulaProgram} from "../model/formula-program";
import {collectFormulaDependencies} from "../features/formula-order";
import {createFormulaEnvironment} from "../formula-environment";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import {PackedGraphCodec} from "../internal/packed-graph";

const registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS);
function logical(expression: string): FormulaProgram {
  try {const ast = parse(tokenize(expression), {functionRegistry: registry}); return {kind: "compiled", ast, ...collectFormulaDependencies(ast)};}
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
  const expressions = ["SUM(A1:A3)", "IF(A1,B1,C1)", "Rate+A1", "Sales[Amount]", "{1,2;3,4}", "LAMBDA(x,x+1)(2)",
    "A1+", "A1 B1", '"unterminated', "A1!+", "()", "A1,A2"];
  expect(expressions).toHaveLength(12);
  for (const expression of expressions) {
    const root = codec.capturePrepared(compiler.compile(expression)); codec.pack([root]);
    expect(materializeStoredProgram(root), expression).toEqual(logical(expression));
    expect(evaluateStoredScalarProgram(root, {currentSheet: "S", numeric: numberBackend, getCellValue: () => null, getRangeValues: () => []})).toBeUndefined();
  }
  compiler.close(); codec.close();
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
    expect(evaluateStoredScalarProgram(root, {currentSheet: "S", numeric: numberBackend, getRangeValues: () => [],
      getCellValue: (sheet, row, col) => {expect([sheet, row, col]).toEqual(["S", 8, 25]); return numberBackend.fromNumber(10);}})).toEqual({kind: "number", value: 18});
  } finally {parsed.mockRestore(); compiler.close(); codec.close();}
});

it("executes captured and mixed-block programs without decoding ASTs and preserves held roots through edits", () => {
  const compiler = new FormulaProgramCompiler(registry), codec = new StoredProgramCodec(), builder = codec.createInitialBuilder();
  for (let row = 0; row < 65; row++) builder.setCaptured(row, 0, compiler.compile(`A${row + 1}+01.00`));
  builder.setCaptured(32, 0, compiler.compile("SUM(A1:A3)"));
  const cells = finish(builder.planFinish()), held = readStoredCell(cells, 31, 0);
  if (!held.present) throw Error("Missing held program");
  const ctx = {currentSheet: "S", numeric: numberBackend, getCellValue: (_sheet: string, row: number) => numberBackend.fromNumber(row + 10), getRangeValues: () => []};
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
