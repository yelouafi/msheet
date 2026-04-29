import { expect } from "vitest";
import type { FormulaDialectOptions } from "../../dialect";
import { tokenize } from "../../tokenizer";
import { parse } from "../../parser";
import { evaluate, type EvalContext } from "../../evaluator";
import type { CellValue } from "@msheet/core/types";
import { SpreadsheetError, ErrorType } from "@msheet/core/errors";
import { numberBackend } from "@msheet/core/numeric";
import { unwrapCellValue } from "../../../../test-utils/cell-values";
import {
  buildDateSerial,
  buildTimeSerial,
  type DateOrderPreference,
} from "@msheet/core/temporal";
import { isArrayValue, isReferenceValue } from "../../reference-value";

type InputScalar = CellValue | number;
type AuditScalarExpectation = InputScalar | SpreadsheetError;

export type AuditGrid = Array<Array<InputScalar>>;

export interface AuditContextOptions {
  locale?: string;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  now?: Date;
  cellInputs?: Record<string, string>;
  currentCell?: {
    row: number;
    col: number;
  };
}

export type AuditConformityTarget =
  | "excel"
  | "google-baseline"
  | "browser-policy"
  | "excluded";

export interface AuditFormulaCase {
  formula: string;
  expected: AuditExpected;
  grid?: AuditGrid;
  cells?: Record<string, InputScalar>;
  dialect?: FormulaDialectOptions;
  context?: AuditContextOptions;
  conformityTarget?: AuditConformityTarget;
}

export type AuditExpected =
  | AuditScalarExpectation
  | AuditMatrixExpectation
  | AuditErrorExpectation
  | AuditApproxExpectation;

interface AuditMatrixExpectation {
  kind: "matrix";
  values: AuditMatrixValue[][];
}

type AuditMatrixValue = AuditScalarExpectation | AuditErrorExpectation;

interface AuditErrorExpectation {
  kind: "error";
  error: ErrorType;
}

interface AuditApproxExpectation {
  kind: "approx";
  value: number;
  digits?: number;
}

const DEFAULT_AUDIT_CONTEXT = {
  locale: "en-US",
  dateOrderPreference: "mdy" as const,
  decimalSeparator: ".",
  thousandsSeparator: ",",
};

function toCellValue(value: InputScalar): CellValue {
  return typeof value === "number" ? numberBackend.fromNumber(value) : value;
}

function gridToCells(grid: AuditGrid): Record<string, InputScalar> {
  const cells: Record<string, InputScalar> = {};
  for (let row = 0; row < grid.length; row++) {
    for (let col = 0; col < grid[row].length; col++) {
      const value = grid[row][col];
      if (value !== null) {
        cells[`${row},${col}`] = value;
      }
    }
  }
  return cells;
}

function makeContext(
  cells: Record<string, InputScalar> = {},
  options: AuditContextOptions = {},
): EvalContext {
  return {
    currentSheet: "Sheet1",
    currentCell: options.currentCell ?? { row: 0, col: 0 },
    numeric: numberBackend,
    locale: options.locale ?? DEFAULT_AUDIT_CONTEXT.locale,
    dateOrderPreference:
      options.dateOrderPreference ?? DEFAULT_AUDIT_CONTEXT.dateOrderPreference,
    decimalSeparator:
      options.decimalSeparator ?? DEFAULT_AUDIT_CONTEXT.decimalSeparator,
    thousandsSeparator:
      options.thousandsSeparator ?? DEFAULT_AUDIT_CONTEXT.thousandsSeparator,
    now: options.now,
    getCellValue(_sheet: string, row: number, col: number): CellValue {
      const key = `${row},${col}`;
      return key in cells ? toCellValue(cells[key]) : null;
    },
    getCellInput(_sheet: string, row: number, col: number): string | null {
      const key = `${row},${col}`;
      return options.cellInputs?.[key] ?? null;
    },
    getRangeValues(
      _sheet: string,
      startRow: number,
      startCol: number,
      endRow: number,
      endCol: number,
    ): CellValue[][] {
      const result: CellValue[][] = [];
      for (let row = startRow; row <= endRow; row++) {
        const outputRow: CellValue[] = [];
        for (let col = startCol; col <= endCol; col++) {
          const key = `${row},${col}`;
          outputRow.push(key in cells ? toCellValue(cells[key]) : null);
        }
        result.push(outputRow);
      }
      return result;
    },
  };
}

function unwrapMatrix(values: CellValue[][]) {
  return values.map((row) =>
    row.map((cell) => unwrapCellValue(cell ?? null) as CellValue),
  );
}

function evaluateFormula(caseSpec: AuditFormulaCase) {
  const cells = caseSpec.cells ?? (caseSpec.grid ? gridToCells(caseSpec.grid) : {});
  const source = caseSpec.formula.startsWith("=")
    ? caseSpec.formula.slice(1)
    : caseSpec.formula;
  let ast;
  try {
    ast = parse(tokenize(source, caseSpec.dialect));
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    return new SpreadsheetError(ErrorType.VALUE, message);
  }
  return evaluate(ast, makeContext(cells, caseSpec.context));
}

function getConformityTarget(caseSpec: AuditFormulaCase): AuditConformityTarget {
  return caseSpec.conformityTarget ?? "excel";
}

function formatCaseLabel(caseSpec: AuditFormulaCase): string {
  return `${caseSpec.formula} (target: ${getConformityTarget(caseSpec)})`;
}

function describeScalarValue(value: CellValue): string {
  if (value instanceof SpreadsheetError) return value.type;
  if (value === null) return "blank";
  if (typeof value === "string") return JSON.stringify(value);
  if (typeof value === "number" || typeof value === "boolean") return String(value);
  return Object.prototype.toString.call(value);
}

function describeResult(result: ReturnType<typeof evaluateFormula>): string {
  if (isArrayValue(result) || isReferenceValue(result)) {
    return `${result.kind} ${result.height}x${result.width}`;
  }
  return describeScalarValue(unwrapCellValue(result) as CellValue);
}

function expectMatrix(
  actual: CellValue[][],
  expected: AuditMatrixExpectation["values"],
  caseLabel: string,
) {
  const actualMatrix = unwrapMatrix(actual);
  expect(actualMatrix, `${caseLabel}: matrix row count`).toHaveLength(
    expected.length,
  );

  for (let row = 0; row < expected.length; row++) {
    expect(
      actualMatrix[row],
      `${caseLabel}: row ${row + 1} width`,
    ).toHaveLength(expected[row].length);
    for (let col = 0; col < expected[row].length; col++) {
      const actualCell = actualMatrix[row][col];
      const expectedCell = expected[row][col];
      if (isErrorExpectation(expectedCell)) {
        expect(
          actualCell,
          `${caseLabel}: cell [${row + 1}, ${col + 1}] should be ${expectedCell.error}`,
        ).toBeInstanceOf(SpreadsheetError);
        expect(
          (actualCell as SpreadsheetError).type,
          `${caseLabel}: cell [${row + 1}, ${col + 1}] error type`,
        ).toBe(expectedCell.error);
      } else {
        expect(
          actualCell,
          `${caseLabel}: cell [${row + 1}, ${col + 1}] value`,
        ).toEqual(expectedCell);
      }
    }
  }
}

function isErrorExpectation(value: unknown): value is AuditErrorExpectation {
  return (
    typeof value === "object" &&
    value !== null &&
    "kind" in value &&
    value.kind === "error"
  );
}

function isApproxExpectation(value: unknown): value is AuditApproxExpectation {
  return (
    typeof value === "object" &&
    value !== null &&
    "kind" in value &&
    value.kind === "approx"
  );
}

function isMatrixExpectation(value: unknown): value is AuditMatrixExpectation {
  return (
    typeof value === "object" &&
    value !== null &&
    "kind" in value &&
    value.kind === "matrix"
  );
}

export function runAuditCase(caseSpec: AuditFormulaCase) {
  const result = evaluateFormula(caseSpec);
  const caseLabel = formatCaseLabel(caseSpec);

  if (isErrorExpectation(caseSpec.expected)) {
    expect(
      result,
      `${caseLabel}: expected ${caseSpec.expected.error}, got ${describeResult(result)}`,
    ).toBeInstanceOf(SpreadsheetError);
    expect(
      (result as SpreadsheetError).type,
      `${caseLabel}: error type`,
    ).toBe(caseSpec.expected.error);
    return;
  }

  if (isApproxExpectation(caseSpec.expected)) {
    const scalar = unwrapCellValue(result) as CellValue;
    if (typeof scalar !== "number") {
      throw new Error(
        `${caseLabel}: expected numeric scalar close to ${caseSpec.expected.value}, got ${describeResult(result)}`,
      );
    }
    const digits = caseSpec.expected.digits ?? 9;
    const expected = caseSpec.expected.value;
    // Tolerance policy: expected strings are rounded display values, so they carry an
    // intrinsic rounding uncertainty of ±0.5·10^-N (where N = digits = decimal-place
    // count of the expected string).  On top of that, we add a relative floor of 1e-9
    // to handle large values where the display string itself has many significant digits.
    // Full formula: absTol = 0.5·10^-digits + 1e-9·|expected|
    const roundingUncertainty = 0.5 * Math.pow(10, -digits);
    const relFloor = 1e-9;
    const absTol = roundingUncertainty + relFloor * Math.abs(expected);
    const actualDiff = Math.abs((scalar as number) - expected);
    if (actualDiff > absTol) {
      throw new Error(
        `${caseLabel}: approximate value — expected ${expected} ± (rounding ${roundingUncertainty} + relative 1e-9), got ${scalar} (diff ${actualDiff})`,
      );
    }
    return;
  }

  if (isMatrixExpectation(caseSpec.expected)) {
    if (isArrayValue(result) || isReferenceValue(result)) {
      expectMatrix(result.values, caseSpec.expected.values, caseLabel);
      return;
    }
    throw new Error(
      `${caseLabel}: expected an array or reference result, got ${describeResult(result)}`,
    );
  }

  const scalar = unwrapCellValue(result) as CellValue;
  expect(
    scalar,
    `${caseLabel}: scalar value (resolved from ${describeResult(result)})`,
  ).toEqual(caseSpec.expected);
}

export function err(error: ErrorType): AuditErrorExpectation {
  return { kind: "error", error };
}

/**
 * Approximate numeric matcher.
 *
 * `digits` is the number of decimal places present in the expected display string
 * (e.g. "0.041666667" → digits=9, "5.73E-20" with explicit digits=21).
 * Default is 9.
 *
 * Tolerance policy (accounts for rounded-display-string uncertainty):
 *   absTol = 0.5·10^(-digits) + 1e-9·|expected|
 *
 * The first term (0.5·10^-digits) is the intrinsic rounding uncertainty of a
 * value displayed with N decimal places.  The second term is a relative floor
 * that preserves relative-tolerance semantics for large values.
 */
export function approx(value: number, digits = 9): AuditApproxExpectation {
  return { kind: "approx", value, digits };
}

export function matrix(
  values: AuditMatrixExpectation["values"],
): AuditMatrixExpectation {
  return { kind: "matrix", values };
}

// Use excelSerial for hand-computed Excel date serials that must not go through buildDateSerial (which inherits the engine's proleptic-Gregorian model and cannot detect the 1900 leap-bug gap).
export function excelSerial(value: number): number {
  return value;
}

export function dateSerial(
  year: number,
  month: number,
  day: number,
  hour = 0,
  minute = 0,
  second = 0,
) {
  return buildDateSerial(year, month, day) + buildTimeSerial(hour, minute, second);
}

export function timeSerial(hour: number, minute: number, second = 0) {
  return buildTimeSerial(hour, minute, second);
}

export { ErrorType };
