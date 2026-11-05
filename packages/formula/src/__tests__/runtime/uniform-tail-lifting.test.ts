import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import {describe, expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {ErrorType, SpreadsheetError, isError} from "@msheet/core/errors";
import type {CellValue} from "@msheet/core/types";
import {liftBinary, liftUnary} from "../../array-lifting";
import type {EvalContext} from "../../eval-context";
import {compileScalarInstructions, evaluate, type ScalarInstruction} from "../../evaluator";
import {parse} from "../../parser";
import {tokenize} from "../../tokenizer";
import {
  blankTailStart, createArrayValue, createUniformTailArrayValue, isArrayLikeValue, isArrayValue, markBlankTail, materializeFormulaResult, uniformRows,
  type FormulaResult,
} from "../../reference-value";

const num = (value: number) => numberBackend.fromNumber(value);
const column = (...cells: CellValue[]): CellValue[][] => cells.map(cell => [cell]);
const dense = (height: number, prefix: CellValue[][], tail: CellValue[]) =>
  createArrayValue({height, width: tail.length, values: Array.from({length: height}, (_, row) => prefix[row] ?? tail)});
const uniform = (height: number, prefix: CellValue[][], tail: CellValue[]) =>
  createUniformTailArrayValue(height, tail.length, [...prefix, Object.freeze(tail) as CellValue[]], prefix.length);
const resources = () => {
  const calls = {array: [] as number[][], tail: [] as number[][]};
  return {calls, resources: {reserveArray: (h: number, w: number) => {calls.array.push([h, w]);}, reserveTail: (h: number, w: number) => {calls.tail.push([h, w]);}}};
};
const cat = (a: CellValue, b: CellValue): CellValue => `${typeof a === "object" && a !== null && "value" in a ? a.value : a}|${typeof b === "object" && b !== null && "value" in b ? b.value : b}`;
const asArray = (result: FormulaResult) => {
  if (!isArrayValue(result)) throw Error("Expected an array");
  return result;
};

describe("uniform-tail arrays", () => {
  it("materialize once, mark only blank tails, and are recognized without materializing", () => {
    let slices = 0;
    const rows = new Proxy([[num(1)], [null]] as CellValue[][], {get: (target, key, receiver) => {if (key === "slice") slices++; return Reflect.get(target, key, receiver);}});
    const blank = createUniformTailArrayValue(1000, 1, rows, 1);
    expect([isArrayValue(blank), isArrayLikeValue(blank), uniformRows(blank)?.start, slices]).toEqual([true, true, 1, 0]);
    const values = blank.values;
    expect([values.length, values[0], values[999], values[1] === values[999], blank.values === values, blankTailStart(values)]).toEqual([1000, [num(1)], [null], true, true, 1]);
    expect(Object.isFrozen(values[1])).toBe(false);
    const text = uniform(1000, [[num(1)]], ["t"]);
    expect([text.values.length, text.values[999], blankTailStart(text.values)]).toEqual([1000, ["t"], 1000]);
    expect([uniformRows(createArrayValue({height: 1, width: 1, values: [[null]]})), uniformRows(null), uniformRows("x")]).toEqual([undefined, undefined, undefined]);
    expect(() => createUniformTailArrayValue(3, 1, [[null]], 1)).toThrow(RangeError);
    expect(() => createUniformTailArrayValue(2, 1, [[null], [null]], 2)).toThrow(RangeError);
    expect(() => createUniformTailArrayValue(5, 2, [[null, null], [null]], 1)).toThrow(RangeError);
  });

  it.each([
    ["blank", [null]], ["text", ["t"]], ["true", [true]], ["false", [false]], ["error", [new SpreadsheetError(ErrorType.NA)]], ["number", [num(2)]],
  ] as const)("a %s tail lifts like the dense array, with operands starting at different rows", (_name, tail) => {
    const left = {prefix: column("a", num(1), true), tail: [...tail] as CellValue[]}, right = {prefix: column(num(5), "b", null, "c", "d", num(9)), tail: [num(3)]};
    const height = 40, spy = resources();
    const lazy = asArray(liftBinary(uniform(height, left.prefix, left.tail), uniform(height, right.prefix, right.tail), cat, {resources: spy.resources, uniformTails: true}));
    const expected = asArray(liftBinary(dense(height, left.prefix, left.tail), dense(height, right.prefix, right.tail), cat));
    expect(uniformRows(lazy)).toMatchObject({start: 6});
    expect(uniformRows(lazy)?.rows).toHaveLength(7);
    expect(lazy.values).toHaveLength(40);
    expect(lazy.values).toEqual(expected.values);
    expect(lazy.values[6]).toBe(lazy.values[39]);
    expect(Object.isFrozen(lazy.values[39])).toBe(true);
    expect(spy.calls).toEqual({array: [[7, 1]], tail: [[33, 1]]});
    // Unary and a scalar operand repeat from row 0 or from the array's own start.
    const unary = asArray(liftUnary(uniform(height, left.prefix, left.tail), value => cat(value, "u"), {resources: resources().resources, uniformTails: true}));
    expect([uniformRows(unary)?.start, unary.values]).toEqual([3, asArray(liftUnary(dense(height, left.prefix, left.tail), value => cat(value, "u"))).values]);
    const scalar = asArray(liftBinary("s", uniform(height, right.prefix, right.tail), cat, {resources: resources().resources, uniformTails: true}));
    expect([uniformRows(scalar)?.start, scalar.values]).toEqual([6, asArray(liftBinary("s", dense(height, right.prefix, right.tail), cat)).values]);
  });

  it("is dense unless it saves rows, opted in and able to charge a tail", () => {
    const spy = resources();
    const operand = uniform(10, column("a", "b"), ["t"]);
    const plain = dense(10, column("a"), ["t"]);
    // Tail of one row, a dense operand, no opt-in or no reserveTail: ordinary lift.
    const lastRow = asArray(liftBinary(uniform(10, column(...Array.from({length: 9}, () => "a")), ["t"]), "s", cat, {resources: spy.resources, uniformTails: true}));
    const mixed = asArray(liftBinary(operand, plain, cat, {resources: spy.resources, uniformTails: true}));
    const plainOptOut = asArray(liftUnary(operand, value => cat(value, "u"), {resources: spy.resources}));
    const noTail = asArray(liftUnary(operand, value => cat(value, "u"), {resources: {reserveArray: spy.resources.reserveArray}, uniformTails: true}));
    expect([lastRow, mixed, plainOptOut, noTail].map(result => [uniformRows(result), result.values.length])).toEqual([[undefined, 10], [undefined, 10], [undefined, 10], [undefined, 10]]);
    expect(spy.calls).toEqual({array: [[10, 1], [10, 1], [10, 1], [10, 1]], tail: []});
  });
});

// Columns A..D of a sheet of H rows; the host knows only where each column ends.
const H = 3000;
const columns: CellValue[][] = [
  ["x", "y", "x", num(5), "", "x", null, "z"], [1, 2, 3, 4, 5, 6].map(num), ["a", "b", "c"], [],
];
const lastRow = (left: number, right: number) => Math.max(...columns.slice(left, right + 1).map(cells => cells.length - 1));
const cellAt = (row: number, col: number): CellValue => columns[col]?.[row] ?? null;

type Host = "dense" | "tail" | "extentOnly";
function createHost(host: Host, limit = Infinity) {
  const log = {reads: [] as string[], extents: 0, steps: 0, arrays: [] as number[][], tails: [] as number[][]};
  const blankRow = (width: number) => Object.freeze(Array.from({length: width}, () => null)) as CellValue[];
  const ctx: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "S", numeric: numberBackend, currentCell: {row: 3, col: 0},
    getCellValue: (_sheet, row, col) => cellAt(row, col),
    getRangeValues: (_sheet, top, left, bottom, right) => {
      log.reads.push(`${top}:${left}:${bottom}:${right}`);
      const last = host === "dense" ? bottom : Math.min(bottom, lastRow(left, right)), rows: CellValue[][] = [];
      for (let row = top; row <= last; row++) rows.push(Array.from({length: right - left + 1}, (_, c) => cellAt(row, left + c)));
      const start = rows.length;
      while (rows.length < bottom - top + 1) rows.push(blankRow(right - left + 1));
      if (start < rows.length) markBlankTail(rows, start);
      return rows;
    },
    resources: {
      step: () => {log.steps++;},
      reserveArray: (height, width) => {log.arrays.push([height, width]); if (height * width > limit) throw Error("array limit");},
      ...(host === "tail" ? {reserveTail: (rows: number, width: number) => {log.tails.push([rows, width]);}} : {}),
    },
    ...(host === "dense" ? {} : {getRangeExtent: (_sheet: string, top: number, left: number, bottom: number, right: number) => {
      log.extents++;
      return Math.min(bottom, Math.max(top - 1, lastRow(left, right)));
    }}),
  };
  return {ctx, log};
}
function run(source: string, host: Host, limit?: number) {
  const {ctx, log} = createHost(host, limit);
  return {result: evaluate(parse(tokenize(source)), ctx), log};
}
function plain(result: FormulaResult) {
  return isArrayLikeValue(result) ? {height: result.height, width: result.width, values: result.values} : result;
}

describe("operators over tall ranges", () => {
  it("unary + never densely materializes a named uniform-tail operand", () => {
    let denseMaterializations = 0;
    const rows = new Proxy([[{kind: "number", value: 7}], Object.freeze([null])] as CellValue[][], {
      get(target, key, receiver) {
        if (key === "slice") return (...args: [number?, number?]) => {
          denseMaterializations++;
          return target.slice(...args);
        };
        return Reflect.get(target, key, receiver);
      },
    });
    const operand = createUniformTailArrayValue(3000, 1, rows, 1);
    const spy = resources();
    const ctx: EvalContext = {...createHost("tail").ctx, names: {X: operand}, resources: spy.resources};
    const result = asArray(evaluate(parse(tokenize("+X")), ctx));
    expect([result.height, result.width, uniformRows(result)?.start]).toEqual([3000, 1, 1]);
    expect(uniformRows(result)?.rows).toEqual([[{kind: "number", value: 7}], [null]]);
    expect(spy.calls).toEqual({array: [[2, 1]], tail: [[2998, 1]]});
    expect(denseMaterializations).toBe(0);
    // Confirm the instrument observes the operand's dense getter when explicitly used.
    expect(operand.values).toHaveLength(3000);
    expect(denseMaterializations).toBe(1);
  });

  // Source, then the row where the shared tail row starts.
  it.each([
    [`A1:A${H}=""`, 8], [`A1:A${H}="x"`, 8], [`A1:A${H}<>"x"`, 8], [`A1:A${H}=B1:B${H}`, 8], [`B1:B${H}+C1:C${H}`, 6], [`1/B1:B${H}`, 6], [`1/A1:A${H}`, 8],
    [`-B1:B${H}`, 6], [`B1:B${H}%`, 6], [`B1:B${H}^2`, 6], [`(A1:B${H}="x")*C1:D${H}`, 8], [`D1:D${H}=""`, 0], [`-D1:D${H}`, 0],
    [`D1:D${H}+D1:D${H}`, 0], [`(A1:A${H}="x")*(B1:B${H}>2)*B1:B${H}`, 8], [`A1:A${H}>=B1:B${H}`, 8], [`+C1:C${H}`, 3], [`(B1:B${H}<>4)*1`, 6],
  ])("%s equals the dense array and keeps one shared tail row from row %i", (source, start) => {
    const lazy = run(source, "tail"), eager = run(source, "dense");
    expect(uniformRows(lazy.result)?.start).toBe(start);
    expect(uniformRows(eager.result)).toBeUndefined();
    expect(plain(lazy.result)).toEqual(plain(eager.result));
    // An empty prefix reads nothing at all; the dense host reads every row.
    expect(lazy.log.reads.length).toBe(start === 0 ? 0 : eager.log.reads.length);
  });

  it("covers every tail type: blank-derived booleans, errors and numbers", () => {
    const tails = (source: string) => {const rows = uniformRows(run(source, "tail").result)?.rows; return rows?.[rows.length - 1];};
    expect([tails(`A1:A${H}=""`), tails(`A1:A${H}<>"x"`), tails(`B1:B${H}*2`), tails(`B1:B${H}<>0`)]).toEqual([[true], [true], [num(0)], [false]]);
    expect(tails(`1/B1:B${H}`)).toEqual([new SpreadsheetError(ErrorType.DIV0)]);
    expect((run(`(A1:B${H}="x")*C1:D${H}`, "tail").result as {width: number}).width).toBe(2);
    expect(tails(`(A1:B${H}="x")*C1:D${H}`)).toHaveLength(2);
  });

  it("charges the operand tail and the computed tail, and reserves only the rows it computes", () => {
    const {log} = run(`A1:A${H}=""`, "tail");
    expect({arrays: log.arrays, tails: log.tails}).toEqual({arrays: [[9, 1]], tails: [[H - 8, 1], [H - 9, 1]]});
    const wide = run(`(A1:B${H}="x")*C1:D${H}`, "tail").log;
    expect({arrays: wide.arrays, tails: wide.tails}).toEqual({arrays: [[9, 2], [9, 2]], tails: [[H - 8, 2], [H - 9, 2], [H - 3, 2], [H - 9, 2]]});
  });

  it("charges the same node steps as the eager read", () => {
    for (const source of [`A1:A${H}=""`, `-B1:B${H}`, `(A1:A${H}="x")*B1:B${H}`]) expect(run(source, "tail").log.steps).toBe(run(source, "dense").log.steps);
  });

  it("stays eager and dense for a host with an extent but no way to charge a tail", () => {
    const {result, log} = run(`A1:A${H}=""`, "extentOnly", 1000);
    expect(isError(result)).toBe(true);
    expect(log.arrays).toEqual([[H, 1]]);
    // The operand was read whole, not as a prefix.
    expect(log.reads).toEqual([`0:0:${H - 1}:0`]);
    expect(uniformRows(run(`A1:A${H}=""`, "extentOnly").result)).toBeUndefined();
    expect(plain(run(`A1:A${H}=""`, "extentOnly").result)).toEqual(plain(run(`A1:A${H}=""`, "dense").result));
    // The same limit lets the lazy path through: only the distinct rows count as an array.
    expect(uniformRows(run(`A1:A${H}=""`, "tail", 1000).result)?.start).toBe(8);
  });

  it("reads small ranges whole and reports a missing-extent mismatch like the dense path", () => {
    const small = run("A1:A5=\"x\"", "tail");
    expect([uniformRows(small.result), small.result]).toEqual([undefined, expect.objectContaining({height: 5, width: 1})]);
    expect(plain(small.result)).toEqual(plain(run("A1:A5=\"x\"", "dense").result));
    expect(isError(run(`A1:A${H}+B1:B${H - 1}`, "tail").result)).toBe(true);
    expect(plain(run(`A1:A${H}+B1:B${H - 1}`, "tail").result)).toEqual(plain(run(`A1:A${H}+B1:B${H - 1}`, "dense").result));
  });

  it("does not make & or @ operands lazy", () => {
    const join = run(`A1:A${H}&"s"`, "tail");
    expect(uniformRows(join.result)).toBeUndefined();
    expect(plain(join.result)).toEqual(plain(run(`A1:A${H}&"s"`, "dense").result));
    expect(join.log.extents).toBe(0);
    const at = run(`@A1:A${H}`, "tail");
    expect(materializeFormulaResult(at.result)).toEqual(num(5));
    expect(at.log.extents).toBe(0);
    expect(at.log.reads).toEqual(["3:0:3:0"]);
  });

  it("reads each operand when it is evaluated, left before right", () => {
    const {ctx, log} = createHost("tail");
    const order: string[] = [];
    const getRangeValues = ctx.getRangeValues;
    ctx.getRangeValues = (...args) => {order.push(`range${args[1]}`); return getRangeValues(...args);};
    ctx.getCellValue = (_sheet, row, col) => {order.push(`cell${col}`); return cellAt(row, col);};
    evaluate(parse(tokenize(`A1:A${H}=B1`)), ctx);
    evaluate(parse(tokenize(`B1=A1:A${H}`)), ctx);
    expect(order).toEqual(["range0", "cell1", "cell1", "range0"]);
    expect(log.extents).toBe(2);
  });

  it("the compiled scalar path reads operands the same way", () => {
    const parameters = {numbers: [0, 0, H - 1, 0], texts: ["x"], numberStart: 0, textStart: 0};
    const range: ScalarInstruction = {type: "range", start: {row: 0, col: 1, sheet: undefined}, end: {row: 2, col: 3, sheet: undefined}};
    const text: ScalarInstruction = {type: "string", value: 0};
    const plan = (op: string): ScalarInstruction => ({type: "binaryOp", op, left: range, right: text});
    const lazy = createHost("tail"), eager = createHost("dense");
    const compiled = compileScalarInstructions(plan("="))(parameters, lazy.ctx);
    expect(uniformRows(compiled)?.start).toBe(8);
    expect(plain(compiled)).toEqual(plain(compileScalarInstructions(plan("="))(parameters, eager.ctx)));
    expect(plain(compiled)).toEqual(plain(evaluate(parse(tokenize(`A1:A${H}="x"`)), createHost("dense").ctx)));
    expect(lazy.log.steps).toBe(eager.log.steps);
    const unary = compileScalarInstructions({type: "unaryOp", op: "-", operand: range})(parameters, createHost("tail").ctx);
    const plusHost = createHost("tail", 9);
    const plus = asArray(compileScalarInstructions({type: "unaryOp", op: "+", operand: range})(parameters, plusHost.ctx));
    expect([plus.height, plus.width, uniformRows(plus)?.start]).toEqual([3000, 1, 8]);
    expect(uniformRows(plus)?.rows).toEqual([["x"], ["y"], ["x"], [{kind: "number", value: 5}], [""], ["x"], [null], ["z"], [null]]);
    expect({arrays: plusHost.log.arrays, tails: plusHost.log.tails, reads: plusHost.log.reads}).toEqual({
      arrays: [[9, 1]], tails: [[2992, 1], [2991, 1]], reads: ["0:0:7:0"],
    });
    const postfix = compileScalarInstructions({type: "postfixOp", operand: range})(parameters, createHost("tail").ctx);
    expect([uniformRows(unary)?.start, uniformRows(postfix)?.start]).toEqual([8, 8]);
    const join = compileScalarInstructions(plan("&"))(parameters, createHost("tail").ctx);
    expect([uniformRows(join), isArrayValue(join)]).toEqual([undefined, true]);
    expect(plain(join)).toEqual(plain(compileScalarInstructions(plan("&"))(parameters, createHost("dense").ctx)));
  });
});
