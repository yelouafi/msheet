import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "@msheet/formula/coercion";
import { describe, expect, it } from "vitest";
import { numberBackend, numericToApproxNumber } from "@msheet/core/numeric";
import { SpreadsheetError, ErrorType } from "@msheet/core/errors";
import type { CellValue } from "@msheet/core/types";
import { evaluate } from "@msheet/formula/evaluator";
import type { EvalContext } from "@msheet/formula/eval-context";
import type { FormulaFunctionDefinition } from "@msheet/formula/function-definition";
import { createFormulaFunctionRegistry } from "@msheet/formula/function-registry";
import { parse } from "@msheet/formula/parser";
import { tokenize } from "@msheet/formula/test-utils/conformity";
import { createArrayValue, createMultiAreaReferenceValue, createReferenceValue, materializeFormulaResult } from "@msheet/formula/reference-value";
import { FORMULA_FUNCTION_PACK as MATH_FUNCTION_PACK } from "@msheet/formula-pack-math";
import { FORMULA_FUNCTION_PACK } from "../index";

function runFormula(
  source: string,
  functions: FormulaFunctionDefinition[] = [],
  onCellRead: () => void = () => {},
  hiddenRows: number[] = [],
) {
  const registry = createFormulaFunctionRegistry([
    FORMULA_FUNCTION_PACK,
    MATH_FUNCTION_PACK,
    { name: "aggregate-evaluation-probes", functions },
  ]);
  const context: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numberBackend),
    currentSheet: "Sheet1",
    numeric: numberBackend,
    functionRegistry: registry,
    isRowManuallyHidden: (_sheet, row) => hiddenRows.includes(row),
    getCellValue: (_sheet, row, col) => {
      onCellRead();
      return row === 0 && col === 0 ? numberBackend.fromNumber(-4) : null;
    },
    getRangeValues: (_sheet, top, left, bottom, right): CellValue[][] => {
      const rows: CellValue[][] = [];
      for (let row = top; row <= bottom; row += 1) {
        const values: CellValue[] = [];
        for (let col = left; col <= right; col += 1) {
          onCellRead();
          values.push(row === 0 && col === 0 ? numberBackend.fromNumber(-4) : null);
        }
        rows.push(values);
      }
      return rows;
    },
  };
  return materializeFormulaResult(evaluate(parse(tokenize(source.slice(1)), { functionRegistry: registry }), context));
}

function numeric(result: ReturnType<typeof runFormula>) {
  if (result === null || typeof result !== "object" || !("kind" in result) || result.kind !== "number") {
    throw new Error("Expected numeric result");
  }
  return numericToApproxNumber(result);
}

describe("aggregate argument evaluation", () => {
  it("reads a computed scalar cell argument once", () => {
    let reads = 0;
    expect(numeric(runFormula("=SUM(ABS(A1))", [], () => { reads += 1; }))).toBe(4);
    expect(reads).toBe(1);
  });

  it("evaluates volatile scalar arguments once in SUM and SUMPRODUCT", () => {
    let calls = 0;
    const tick: FormulaFunctionDefinition = {
      id: "tick", canonicalName: "TICK", category: "test", volatile: true,
      impl: () => numberBackend.fromNumber(++calls),
    };
    expect(numeric(runFormula("=SUM(TICK())", [tick]))).toBe(1);
    expect(calls).toBe(1);
    calls = 0;
    expect(numeric(runFormula("=SUMPRODUCT(TICK())", [tick]))).toBe(1);
    expect(calls).toBe(1);
  });

  it("evaluates computed arrays and reference-valued arguments once", () => {
    let arrays = 0, references = 0;
    const functions: FormulaFunctionDefinition[] = [
      { id: "arrayprobe", canonicalName: "ARRAYPROBE", category: "test",
        impl: () => {
          arrays += 1;
          return createArrayValue({ height: 1, width: 2, values: [[numberBackend.fromNumber(2), numberBackend.fromNumber(3)]] });
        } },
      { id: "referenceprobe", canonicalName: "REFERENCEPROBE", category: "test",
        impl: () => {
          references += 1;
          return createReferenceValue({ sheet: "Sheet1", startRow: 0, startCol: 0, height: 1, width: 2,
            values: [[numberBackend.fromNumber(2), "text"]] });
        } },
    ];
    expect(numeric(runFormula("=SUM(ARRAYPROBE())", functions))).toBe(5);
    expect(arrays).toBe(1);
    expect(numeric(runFormula("=SUM(REFERENCEPROBE())", functions))).toBe(2);
    expect(references).toBe(1);
    expect(numeric(runFormula("=SUMPRODUCT(ARRAYPROBE())", functions))).toBe(5);
    expect(arrays).toBe(2);
    expect(numeric(runFormula("=SUMPRODUCT(REFERENCEPROBE())", functions))).toBe(2);
    expect(references).toBe(2);
  });

  it("preserves each computed reference area's row metadata", () => {
    let calls = 0;
    const multi: FormulaFunctionDefinition = {
      id: "multiprobe", canonicalName: "MULTIPROBE", category: "test",
      impl: () => {
        calls += 1;
        return createMultiAreaReferenceValue([
          createReferenceValue({sheet: "Sheet1", startRow: 0, startCol: 0, height: 1, width: 1,
            values: [[numberBackend.fromNumber(2)]]}),
          createReferenceValue({sheet: "Sheet1", startRow: 1, startCol: 0, height: 1, width: 1,
            values: [[numberBackend.fromNumber(3)]]}),
        ]);
      },
    };
    expect(numeric(runFormula("=SUM(MULTIPROBE())", [multi]))).toBe(5);
    expect(calls).toBe(1);
    expect(numeric(runFormula("=SUBTOTAL(109,MULTIPROBE())", [multi], () => {}, [1]))).toBe(2);
    expect(calls).toBe(2);
  });

  it("evaluates an error-producing argument once and preserves its error", () => {
    let calls = 0;
    const failure: FormulaFunctionDefinition = {
      id: "failprobe", canonicalName: "FAILPROBE", category: "test",
      impl: () => { calls += 1; return new SpreadsheetError(ErrorType.DIV0); },
    };
    const result = runFormula("=SUM(FAILPROBE())", [failure]);
    expect(result).toBeInstanceOf(SpreadsheetError);
    expect((result as SpreadsheetError).type).toBe(ErrorType.DIV0);
    expect(calls).toBe(1);
  });
});
