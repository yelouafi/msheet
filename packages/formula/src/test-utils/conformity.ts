import {resolveValueConversion} from "../coercion";
import { expect } from "vitest";
import type { FormulaDialectOptions } from "../dialect";
import { tokenize as tokenizeWithDialect } from "../tokenizer";
import { parse } from "../parser";
import { evaluate } from "../evaluator";
import type { CellValue } from "@msheet/core/types";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import {
  buildDateSerial,
  buildTimeSerial,
  type DateOrderPreference,
  type EvaluationClock,
  captureEvaluationClock,
} from "@msheet/core/temporal";
import type { FormulaFunctionPack } from "../function-pack";
import {
  createFormulaFunctionRegistry,
  type FormulaFunctionRegistry,
} from "../function-registry";
import type { EvalContext } from "../eval-context";
import {
  isArrayValue,
  isReferenceValue,
  materializeFormulaResult,
  type FormulaResult,
} from "../reference-value";

type InputScalar = CellValue | number;
type AuditScalarExpectation = InputScalar | SpreadsheetError;

export type AuditGrid = Array<Array<InputScalar>>;

export interface AuditContextOptions {
  locale?: string;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  currencySymbol?: string;
  clock?: EvaluationClock;
  cellInputs?: Record<string, string>;
  filteredRows?: Iterable<number>;
  filterMode?: boolean;
  hiddenRows?: Iterable<number>;
  currentCell?: {
    row: number;
    col: number;
  };
  resolvePivotData?: EvalContext["resolvePivotData"];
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

type AuditMatrixValue =
  | AuditScalarExpectation
  | AuditErrorExpectation
  | AuditApproxExpectation;

interface AuditErrorExpectation {
  kind: "error";
  error: ErrorType;
}

interface AuditApproxExpectation {
  kind: "approx";
  value: number;
  digits?: number;
}

export interface AuditRunnerOptions {
  packs?: readonly FormulaFunctionPack[];
  registry?: FormulaFunctionRegistry;
}

const DEFAULT_AUDIT_CONTEXT = {
  locale: "en-US",
  dateOrderPreference: "mdy" as const,
  decimalSeparator: ".",
  thousandsSeparator: ",",
};

// Audit cases are written in the en-US formula grammar. Without an explicit
// locale or separator the tokenizer would follow the host locale, so pin it.
function resolveAuditDialect(
  dialect: FormulaDialectOptions | undefined,
): FormulaDialectOptions {
  if (dialect?.locale !== undefined || dialect?.decimalSeparator !== undefined) {
    return dialect;
  }
  return { ...dialect, decimalSeparator: "." };
}

/** Tokenizes in the en-US formula grammar unless the dialect names another. */
export function tokenize(
  source: string,
  dialect?: FormulaDialectOptions,
): ReturnType<typeof tokenizeWithDialect> {
  return tokenizeWithDialect(source, resolveAuditDialect(dialect));
}

function toCellValue(value: InputScalar): CellValue {
  return typeof value === "number" ? numberBackend.fromNumber(value) : value;
}

function unwrapCellValue(value: CellValue | FormulaResult): string | number | boolean | null | object {
  const materialized = materializeFormulaResult(value);
  if (isNumericValue(materialized)) return numericToApproxNumber(materialized);
  return materialized;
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
  registry: FormulaFunctionRegistry,
  cells: Record<string, InputScalar> = {},
  options: AuditContextOptions = {},
): EvalContext {
  const filteredRows = new Set(options.filteredRows ?? []);
  const hiddenRows = new Set(options.hiddenRows ?? []);
  return {
    currentSheet: "Sheet1",
    currentCell: options.currentCell ?? { row: 0, col: 0 },
    numeric: numberBackend,
    functionRegistry: registry,
    conversion: resolveValueConversion({...DEFAULT_AUDIT_CONTEXT, ...options}, numberBackend),
    clock: options.clock ?? captureEvaluationClock(new Date("2026-11-05T12:00:00Z")),
    resolvePivotData: options.resolvePivotData,
    getCellValue(_sheet: string, row: number, col: number): CellValue {
      const key = `${row},${col}`;
      return key in cells ? toCellValue(cells[key]) : null;
    },
    getCellInput(_sheet: string, row: number, col: number): string | null {
      const key = `${row},${col}`;
      return options.cellInputs?.[key] ?? null;
    },
    isSheetFilterMode() {return options.filterMode ?? false;},
    isRowFiltered(_sheet: string, row: number): boolean {
      return filteredRows.has(row);
    },
    isRowManuallyHidden(_sheet: string, row: number): boolean {
      return hiddenRows.has(row);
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

function evaluateFormula(
  caseSpec: AuditFormulaCase,
  registry: FormulaFunctionRegistry,
) {
  const cells = caseSpec.cells ?? (caseSpec.grid ? gridToCells(caseSpec.grid) : {});
  const source = caseSpec.formula.startsWith("=")
    ? caseSpec.formula.slice(1)
    : caseSpec.formula;
  let ast;
  try {
    ast = parse(tokenize(source, caseSpec.dialect), { functionRegistry: registry });
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    return new SpreadsheetError(ErrorType.VALUE, message);
  }
  return evaluate(ast, makeContext(registry, cells, caseSpec.context));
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
      } else if (isApproxExpectation(expectedCell)) {
        if (typeof actualCell !== "number") {
          throw new Error(
            `${caseLabel}: cell [${row + 1}, ${col + 1}] should be numeric, got ${describeScalarValue(actualCell as CellValue)}`,
          );
        }
        const digits = expectedCell.digits ?? 9;
        const expected = expectedCell.value;
        const roundingUncertainty = 0.5 * Math.pow(10, -digits);
        const relFloor = 1e-9;
        const absTol = roundingUncertainty + relFloor * Math.abs(expected);
        const actualDiff = Math.abs(actualCell - expected);
        if (actualDiff > absTol) {
          throw new Error(
            `${caseLabel}: cell [${row + 1}, ${col + 1}] approximate value - expected ${expected} +/- (rounding ${roundingUncertainty} + relative 1e-9), got ${actualCell} (diff ${actualDiff})`,
          );
        }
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

export function runAuditCase(
  caseSpec: AuditFormulaCase,
  options: AuditRunnerOptions = {},
) {
  const registry = options.registry ?? createFormulaFunctionRegistry(options.packs ?? []);
  const result = evaluateFormula(caseSpec, registry);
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

export function createFormulaPackAuditRunner(
  packs: readonly FormulaFunctionPack[] | FormulaFunctionPack,
) {
  const registry = createFormulaFunctionRegistry(Array.isArray(packs) ? packs : [packs]);
  return (caseSpec: AuditFormulaCase) => runAuditCase(caseSpec, { registry });
}

export function expectFormulaPackMetadataCoverage(
  pack: FormulaFunctionPack,
): void {
  const functionIds = (pack.functions ?? []).map((definition) => definition.id).sort();

  expect(Object.keys(pack.signatures ?? {}).sort()).toEqual(functionIds);

  for (const locale of ["en", "fr"] as const) {
    const bundle = pack.localeBundles?.find((entry) => entry.locale === locale);
    expect(bundle).toBeDefined();
    expect(Object.keys(bundle?.functions ?? {}).sort()).toEqual(functionIds);

    for (const functionId of functionIds) {
      const parameterIds = pack.signatures?.[functionId]?.parameters.map((parameter) => parameter.id) ?? [];
      expect(Object.keys(bundle?.functions[functionId]?.parameters ?? {}).sort()).toEqual(
        parameterIds.sort(),
      );
    }
  }
}

export function err(error: ErrorType): AuditErrorExpectation {
  return { kind: "error", error };
}

export function approx(value: number, digits = 9): AuditApproxExpectation {
  return { kind: "approx", value, digits };
}

export function matrix(
  values: AuditMatrixExpectation["values"],
): AuditMatrixExpectation {
  return { kind: "matrix", values };
}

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
