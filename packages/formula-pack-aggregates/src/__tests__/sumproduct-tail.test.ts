import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import { expect, it } from "vitest";
import { numberBackend } from "@msheet/core/numeric";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import type { CellValue } from "@msheet/core/types";
import { evaluate } from "@msheet/formula/evaluator";
import type { EvalContext } from "@msheet/formula/eval-context";
import { createFormulaFunctionRegistry } from "@msheet/formula/function-registry";
import { parse } from "@msheet/formula/parser";
import { tokenize } from "@msheet/formula/test-utils/conformity";
import { markBlankTail, materializeFormulaResult } from "@msheet/formula/reference-value";
import { FORMULA_FUNCTION_PACK } from "../index";

// Columns A..G of H rows; the host knows only where each column ends.
const H = 3000;
const n = (value: number) => numberBackend.fromNumber(value);
const columns: CellValue[][] = [
  ["x", "y", "x", n(5), "", "x", null, "z"],
  [1, 2, 3, 4, 5, 6, 7, 8].map(value => n(value * 1.1)),
  ["a", "b", "c"], [],
  [n(2), new SpreadsheetError(ErrorType.NA), n(4)],
  [n(1), n(2), n(3)],
  [n(0.1), true, "t"],
];
const lastRow = (left: number, right: number) => Math.max(...columns.slice(left, right + 1).map(cells => cells.length - 1));
const cellAt = (row: number, col: number): CellValue => columns[col]?.[row] ?? null;

function run(source: string, tail: boolean) {
  let cells = 0;
  const read = (top: number, left: number, bottom: number, right: number) => {
    const last = tail ? Math.min(bottom, lastRow(left, right)) : bottom, rows: CellValue[][] = [];
    for (let row = top; row <= last; row++) rows.push(Array.from({ length: right - left + 1 }, (_, c) => { cells++; return cellAt(row, left + c); }));
    const start = rows.length;
    while (rows.length < bottom - top + 1) rows.push(Object.freeze(Array.from({ length: right - left + 1 }, () => null)) as CellValue[]);
    if (start < rows.length) markBlankTail(rows, start);
    return rows;
  };
  const context: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "S", numeric: numberBackend, functionRegistry: createFormulaFunctionRegistry([FORMULA_FUNCTION_PACK]),
    getCellValue: (_sheet, row, col) => cellAt(row, col),
    getRangeValues: (_sheet, top, left, bottom, right) => read(top, left, bottom, right),
    ...(tail ? { getRangeExtent: (_s: string, top: number, left: number, bottom: number, right: number) => Math.min(bottom, Math.max(top - 1, lastRow(left, right))),
      resources: { reserveTail: () => {} } } : {}),
  };
  return { result: materializeFormulaResult(evaluate(parse(tokenize(source), { functionRegistry: context.functionRegistry }), context)), cells };
}
const value = (source: string) => run(source, true).result;

it.each([
  `SUMPRODUCT((A1:A${H}="x")*B1:B${H})`, `SUMPRODUCT(--(A1:A${H}="x"),B1:B${H})`, `SUMPRODUCT(--(A1:A${H}<>"x"))`,
  `SUMPRODUCT((A1:B${H}<>"x")*1)`, `SUMPRODUCT((A1:A${H}<>"x")*0.1)`, `SUMPRODUCT(1/(A1:A${H}<>""))`,
  `SUMPRODUCT(1/(A1:A${H}<>""),B1:B${H}+"a")`, `SUMPRODUCT(B1:B${H}+"a",1/(A1:A${H}<>""))`, `SUMPRODUCT(1/(A1:A${H}<>""),B1:B10)`,
  `SUMPRODUCT(A1:A${H}&"")`, `SUMPRODUCT(1/(C1:C${H}<>""))`, `SUMPRODUCT(LEN(C1:C${H}),1/(C1:C${H}<>""))`, `SUMPRODUCT(A1:A${H}="x")`,
  `SUMPRODUCT((A1:A${H}="x")*B1:B${H},B1:B${H})`, `SUMPRODUCT(B1:B${H}*B1:B${H})`, `SUMPRODUCT((A1:B${H}="x")*(B1:C${H}<>"b"))`,
  `SUMPRODUCT(G1:G${H})`, `SUMPRODUCT(-(D1:D${H}=""))`, `SUMPRODUCT(1/E1:E${H})`, `SUMPRODUCT(1/F1:F${H},E1:E${H}+0)`,
  `SUMPRODUCT((A1:A${H}="")*0.1)`, `SUMPRODUCT((A1:B${H}="")*(F1:G${H}<>"zz"))`,
])("computes %s exactly as a full scan", source => {
  expect(run(source, true).result).toEqual(run(source, false).result);
});

it("reads only the used rows", () => {
  const source = `SUMPRODUCT((A1:A${H}="x")*B1:B${H})`;
  expect(run(source, true).cells).toBeLessThan(40);
  expect(run(source, false).result).toEqual(n((1 + 3 + 6) * 1.1));
});

it("counts blank tails as TRUE or 0 and text or booleans as 0, like Excel", () => {
  // A holds "x" in rows 0, 2 and 5; blank, empty and every row past the last count as "".
  expect([value(`SUMPRODUCT((A1:A${H}="x")*1)`), value(`SUMPRODUCT(--(A1:A${H}="x"))`)]).toEqual([n(3), n(3)]);
  expect([value(`SUMPRODUCT(--(A1:A${H}=""))`), value(`SUMPRODUCT(--(D1:D${H}=""))`)]).toEqual([n(H - 6), n(H)]);
  // Booleans are not numbers in a bare array argument; multiplied they are.
  expect([value(`SUMPRODUCT(A1:A${H}<>"x")`), value(`SUMPRODUCT((A1:A${H}<>"x")*1)`)]).toEqual([n(0), n(H - 3)]);
  expect([value(`SUMPRODUCT(D1:D${H})`), value(`SUMPRODUCT(D1:D${H},D1:D${H})`), value(`SUMPRODUCT(G1:G${H})`)]).toEqual([n(0), n(0), n(0.1)]);
});

it("adds the shared tail row by row like a full scan, not as a product", () => {
  // Sequential addition of 0.1 differs from 2994 * 0.1 (Excel 16.114.1 probe: whole-column 0.1 tail).
  let sequential = 0;
  for (let row = 0; row < H - 6; row++) sequential += 0.1;
  expect(sequential).not.toBe((H - 6) * 0.1);
  expect(value(`SUMPRODUCT((A1:A${H}="")*0.1)`)).toEqual(n(sequential));
  // Integers beyond 2^53 in total round differently as a product (2994 * v is 8982000000000003000).
  let large = 0;
  for (let row = 0; row < H - 6; row++) large += 3000000000000001;
  expect(large).not.toBe((H - 6) * 3000000000000001);
  expect(value(`SUMPRODUCT((A1:A${H}="")*3000000000000001)`)).toEqual(n(large));
  // Integers whose every partial sum is exact are simply multiplied.
  expect(value(`SUMPRODUCT((A1:A${H}="")*7)`)).toEqual(n(7 * (H - 6)));
});

it("returns the first error of each argument in order, its used rows before its tail", () => {
  // E: 2, #N/A, 4 and a blank tail: 1/E is #N/A on row 1 and #DIV/0! in the tail.
  expect(value(`SUMPRODUCT(1/E1:E${H})`)).toEqual(new SpreadsheetError(ErrorType.NA));
  // F: 1, 2, 3 then blank: 1/F is #DIV/0! only in the tail; the second argument's used rows follow.
  expect(value(`SUMPRODUCT(1/F1:F${H},E1:E${H}+0)`)).toEqual(new SpreadsheetError(ErrorType.DIV0));
  expect(value(`SUMPRODUCT(E1:E${H}+0,1/F1:F${H})`)).toEqual(new SpreadsheetError(ErrorType.NA));
  expect(value(`SUMPRODUCT(1/E1:E${H},1/F1:F${H})`)).toEqual(new SpreadsheetError(ErrorType.NA));
});

it("compares the whole shape of the arguments, not the used rows", () => {
  expect(value(`SUMPRODUCT((A1:A${H}="x")*1,B1:B${H - 1})`)).toEqual(new SpreadsheetError(ErrorType.VALUE));
  expect(value(`SUMPRODUCT((A1:A${H}="x")*1,B1:B10)`)).toEqual(new SpreadsheetError(ErrorType.VALUE));
  expect(value(`SUMPRODUCT((A1:A${H}="x")*1,C1:C${H})`)).toEqual(n(0));
  expect(value(`SUMPRODUCT((A1:A${H}="x")*1,F1:F${H})`)).toEqual(n(1 + 3));
  expect(value(`SUMPRODUCT((A1:B${H}="x")*1,F1:F${H})`)).toEqual(new SpreadsheetError(ErrorType.VALUE));
});

it("multiplies every column of a wide tail", () => {
  // Width 2: (A:B = "") is TRUE for B's blank rows only past row 7; C:D is blank in both columns.
  expect(value(`SUMPRODUCT((A1:B${H}="")*(C1:D${H}=""))`)).toEqual(run(`SUMPRODUCT((A1:B${H}="")*(C1:D${H}=""))`, false).result);
  expect(value(`SUMPRODUCT((C1:D${H}="")*1)`)).toEqual(n(2 * H - 3));
});
