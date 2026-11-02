import type { CellValue } from "@msheet/core/types";
import type { FormulaEvaluationResources } from "./eval-context";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import {
  createArrayValue,
  createUniformTailArrayValue,
  isArrayLikeValue,
  uniformRows,
  type FormulaArrayValue,
  type FormulaResult,
} from "./reference-value";

export interface ArrayLiftShape {
  height: number;
  width: number;
}

export interface ArrayLiftPosition {
  rowIndex: number;
  colIndex: number;
}

interface LiftOptions {
  resources?: FormulaEvaluationResources;
  propagateErrors?: boolean;
  /** Operators only: mapCell ignores position, so operands' uniform tails give a uniform tail. */
  uniformTails?: boolean;
}

export function resolveArrayLiftShape(
  values: readonly FormulaResult[],
): ArrayLiftShape | null | SpreadsheetError {
  let shape: ArrayLiftShape | null = null;

  for (const value of values) {
    if (!isArrayLikeValue(value)) continue;

    if (shape === null) {
      shape = {
        height: value.height,
        width: value.width,
      };
      continue;
    }

    if (value.height !== shape.height || value.width !== shape.width) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
  }

  return shape;
}

export function getLiftedElement(
  value: FormulaResult,
  rowIndex: number,
  colIndex: number,
): CellValue {
  if (!isArrayLikeValue(value)) return value;
  return value.values[rowIndex]?.[colIndex] ?? null;
}

/** Element access that reads a uniform-tail array through its distinct rows, never its dense `.values`. */
function elementReader(value: FormulaResult): (rowIndex: number, colIndex: number) => CellValue {
  if (!isArrayLikeValue(value)) return () => value;
  const uniform = uniformRows(value);
  if (uniform) return (rowIndex, colIndex) => uniform.rows[Math.min(rowIndex, uniform.start)][colIndex] ?? null;
  return (rowIndex, colIndex) => value.values[rowIndex]?.[colIndex] ?? null;
}

/** Row from which every row of the lift repeats: scalars repeat from 0, uniform arrays from their start. */
function liftTailStart(operands: readonly FormulaResult[], shape: ArrayLiftShape, resources: FormulaEvaluationResources | undefined): number {
  if (!resources?.reserveTail) return shape.height;
  let start = 0;
  for (const operand of operands) if (isArrayLikeValue(operand)) start = Math.max(start, uniformRows(operand)?.start ?? shape.height);
  return start;
}

export function createLiftedArrayValue(
  shape: ArrayLiftShape,
  getCell: (position: ArrayLiftPosition) => CellValue,
  resources?: FormulaEvaluationResources,
  tailStart = shape.height,
): FormulaArrayValue {
  if (tailStart < shape.height - 1 && resources?.reserveTail) {
    // Rows past tailStart are equal: compute one, charge the rest as the dense array would.
    resources.reserveArray?.(tailStart + 1, shape.width);
    resources.reserveTail(shape.height - tailStart - 1, shape.width);
    const rows = Array.from({ length: tailStart + 1 }, (_, rowIndex) => (
      Array.from({ length: shape.width }, (_, colIndex) => getCell({ rowIndex, colIndex }))
    ));
    Object.freeze(rows[tailStart]);
    return createUniformTailArrayValue(shape.height, shape.width, rows, tailStart);
  }
  resources?.reserveArray?.(shape.height, shape.width);
  return createArrayValue({
    height: shape.height,
    width: shape.width,
    values: Array.from({ length: shape.height }, (_, rowIndex) => (
      Array.from({ length: shape.width }, (_, colIndex) => getCell({ rowIndex, colIndex }))
    )),
  });
}

export function liftUnary(
  value: FormulaResult,
  mapCell: (value: CellValue, position: ArrayLiftPosition) => CellValue,
  options: LiftOptions = {},
): FormulaResult {
  const shape = resolveArrayLiftShape([value]);
  if (isError(shape)) return shape;

  if (shape === null) {
    if (isArrayLikeValue(value)) return new SpreadsheetError(ErrorType.VALUE);
    if (options.propagateErrors !== false && isError(value)) return value;
    return mapCell(value, { rowIndex: 0, colIndex: 0 });
  }

  const at = options.uniformTails ? elementReader(value) : (rowIndex: number, colIndex: number) => getLiftedElement(value, rowIndex, colIndex);
  return createLiftedArrayValue(shape, (position) => {
    const cell = at(position.rowIndex, position.colIndex);
    if (options.propagateErrors !== false && isError(cell)) return cell;
    return mapCell(cell, position);
  }, options.resources, options.uniformTails ? liftTailStart([value], shape, options.resources) : undefined);
}

export function liftBinary(
  left: FormulaResult,
  right: FormulaResult,
  mapCell: (
    left: CellValue,
    right: CellValue,
    position: ArrayLiftPosition,
  ) => CellValue,
  options: LiftOptions = {},
): FormulaResult {
  const shape = resolveArrayLiftShape([left, right]);
  if (isError(shape)) return shape;

  if (shape === null) {
    if (isArrayLikeValue(left) || isArrayLikeValue(right)) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    if (options.propagateErrors !== false) {
      if (isError(left)) return left;
      if (isError(right)) return right;
    }
    return mapCell(left, right, { rowIndex: 0, colIndex: 0 });
  }

  const leftAt = options.uniformTails ? elementReader(left) : (rowIndex: number, colIndex: number) => getLiftedElement(left, rowIndex, colIndex);
  const rightAt = options.uniformTails ? elementReader(right) : (rowIndex: number, colIndex: number) => getLiftedElement(right, rowIndex, colIndex);
  return createLiftedArrayValue(shape, (position) => {
    const leftCell = leftAt(position.rowIndex, position.colIndex);
    const rightCell = rightAt(position.rowIndex, position.colIndex);
    if (options.propagateErrors !== false) {
      if (isError(leftCell)) return leftCell;
      if (isError(rightCell)) return rightCell;
    }
    return mapCell(leftCell, rightCell, position);
  }, options.resources, options.uniformTails ? liftTailStart([left, right], shape, options.resources) : undefined);
}

export function liftTernary(
  first: FormulaResult,
  second: FormulaResult,
  third: FormulaResult,
  mapCell: (
    first: CellValue,
    second: CellValue,
    third: CellValue,
    position: ArrayLiftPosition,
  ) => CellValue,
  options: LiftOptions = {},
): FormulaResult {
  const shape = resolveArrayLiftShape([first, second, third]);
  if (isError(shape)) return shape;

  if (shape === null) {
    if (isArrayLikeValue(first) || isArrayLikeValue(second) || isArrayLikeValue(third)) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    if (options.propagateErrors !== false) {
      if (isError(first)) return first;
      if (isError(second)) return second;
      if (isError(third)) return third;
    }
    return mapCell(first, second, third, { rowIndex: 0, colIndex: 0 });
  }

  return createLiftedArrayValue(shape, (position) => {
    const firstCell = getLiftedElement(first, position.rowIndex, position.colIndex);
    const secondCell = getLiftedElement(second, position.rowIndex, position.colIndex);
    const thirdCell = getLiftedElement(third, position.rowIndex, position.colIndex);
    if (options.propagateErrors !== false) {
      if (isError(firstCell)) return firstCell;
      if (isError(secondCell)) return secondCell;
      if (isError(thirdCell)) return thirdCell;
    }
    return mapCell(firstCell, secondCell, thirdCell, position);
  }, options.resources);
}

export function liftQuaternary(
  first: FormulaResult,
  second: FormulaResult,
  third: FormulaResult,
  fourth: FormulaResult,
  mapCell: (
    first: CellValue,
    second: CellValue,
    third: CellValue,
    fourth: CellValue,
    position: ArrayLiftPosition,
  ) => CellValue,
  options: LiftOptions = {},
): FormulaResult {
  const shape = resolveArrayLiftShape([first, second, third, fourth]);
  if (isError(shape)) return shape;

  if (shape === null) {
    if (
      isArrayLikeValue(first) ||
      isArrayLikeValue(second) ||
      isArrayLikeValue(third) ||
      isArrayLikeValue(fourth)
    ) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    if (options.propagateErrors !== false) {
      if (isError(first)) return first;
      if (isError(second)) return second;
      if (isError(third)) return third;
      if (isError(fourth)) return fourth;
    }
    return mapCell(first, second, third, fourth, { rowIndex: 0, colIndex: 0 });
  }

  return createLiftedArrayValue(shape, (position) => {
    const firstCell = getLiftedElement(first, position.rowIndex, position.colIndex);
    const secondCell = getLiftedElement(second, position.rowIndex, position.colIndex);
    const thirdCell = getLiftedElement(third, position.rowIndex, position.colIndex);
    const fourthCell = getLiftedElement(fourth, position.rowIndex, position.colIndex);
    if (options.propagateErrors !== false) {
      if (isError(firstCell)) return firstCell;
      if (isError(secondCell)) return secondCell;
      if (isError(thirdCell)) return thirdCell;
      if (isError(fourthCell)) return fourthCell;
    }
    return mapCell(firstCell, secondCell, thirdCell, fourthCell, position);
  }, options.resources);
}

export function liftQuinary(
  first: FormulaResult,
  second: FormulaResult,
  third: FormulaResult,
  fourth: FormulaResult,
  fifth: FormulaResult,
  mapCell: (
    first: CellValue,
    second: CellValue,
    third: CellValue,
    fourth: CellValue,
    fifth: CellValue,
    position: ArrayLiftPosition,
  ) => CellValue,
  options: LiftOptions = {},
): FormulaResult {
  const shape = resolveArrayLiftShape([first, second, third, fourth, fifth]);
  if (isError(shape)) return shape;

  if (shape === null) {
    if (
      isArrayLikeValue(first) ||
      isArrayLikeValue(second) ||
      isArrayLikeValue(third) ||
      isArrayLikeValue(fourth) ||
      isArrayLikeValue(fifth)
    ) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    if (options.propagateErrors !== false) {
      if (isError(first)) return first;
      if (isError(second)) return second;
      if (isError(third)) return third;
      if (isError(fourth)) return fourth;
      if (isError(fifth)) return fifth;
    }
    return mapCell(first, second, third, fourth, fifth, { rowIndex: 0, colIndex: 0 });
  }

  return createLiftedArrayValue(shape, (position) => {
    const firstCell = getLiftedElement(first, position.rowIndex, position.colIndex);
    const secondCell = getLiftedElement(second, position.rowIndex, position.colIndex);
    const thirdCell = getLiftedElement(third, position.rowIndex, position.colIndex);
    const fourthCell = getLiftedElement(fourth, position.rowIndex, position.colIndex);
    const fifthCell = getLiftedElement(fifth, position.rowIndex, position.colIndex);
    if (options.propagateErrors !== false) {
      if (isError(firstCell)) return firstCell;
      if (isError(secondCell)) return secondCell;
      if (isError(thirdCell)) return thirdCell;
      if (isError(fourthCell)) return fourthCell;
      if (isError(fifthCell)) return fifthCell;
    }
    return mapCell(
      firstCell,
      secondCell,
      thirdCell,
      fourthCell,
      fifthCell,
      position,
    );
  }, options.resources);
}

export function liftSenary(
  first: FormulaResult,
  second: FormulaResult,
  third: FormulaResult,
  fourth: FormulaResult,
  fifth: FormulaResult,
  sixth: FormulaResult,
  mapCell: (
    first: CellValue,
    second: CellValue,
    third: CellValue,
    fourth: CellValue,
    fifth: CellValue,
    sixth: CellValue,
    position: ArrayLiftPosition,
  ) => CellValue,
  options: LiftOptions = {},
): FormulaResult {
  const shape = resolveArrayLiftShape([first, second, third, fourth, fifth, sixth]);
  if (isError(shape)) return shape;

  if (shape === null) {
    if (
      isArrayLikeValue(first) ||
      isArrayLikeValue(second) ||
      isArrayLikeValue(third) ||
      isArrayLikeValue(fourth) ||
      isArrayLikeValue(fifth) ||
      isArrayLikeValue(sixth)
    ) {
      return new SpreadsheetError(ErrorType.VALUE);
    }
    if (options.propagateErrors !== false) {
      if (isError(first)) return first;
      if (isError(second)) return second;
      if (isError(third)) return third;
      if (isError(fourth)) return fourth;
      if (isError(fifth)) return fifth;
      if (isError(sixth)) return sixth;
    }
    return mapCell(first, second, third, fourth, fifth, sixth, { rowIndex: 0, colIndex: 0 });
  }

  return createLiftedArrayValue(shape, (position) => {
    const firstCell = getLiftedElement(first, position.rowIndex, position.colIndex);
    const secondCell = getLiftedElement(second, position.rowIndex, position.colIndex);
    const thirdCell = getLiftedElement(third, position.rowIndex, position.colIndex);
    const fourthCell = getLiftedElement(fourth, position.rowIndex, position.colIndex);
    const fifthCell = getLiftedElement(fifth, position.rowIndex, position.colIndex);
    const sixthCell = getLiftedElement(sixth, position.rowIndex, position.colIndex);
    if (options.propagateErrors !== false) {
      if (isError(firstCell)) return firstCell;
      if (isError(secondCell)) return secondCell;
      if (isError(thirdCell)) return thirdCell;
      if (isError(fourthCell)) return fourthCell;
      if (isError(fifthCell)) return fifthCell;
      if (isError(sixthCell)) return sixthCell;
    }
    return mapCell(
      firstCell,
      secondCell,
      thirdCell,
      fourthCell,
      fifthCell,
      sixthCell,
      position,
    );
  }, options.resources);
}
