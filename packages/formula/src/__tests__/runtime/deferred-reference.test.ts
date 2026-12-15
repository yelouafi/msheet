import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import {expect, it} from 'vitest';
import {numberBackend as numeric} from '@msheet/core/numeric';
import {ErrorType} from '@msheet/core/errors';
import {createDeferredReferenceValue, createDeferredMultiAreaReferenceValue, selectReferenceCell,
  isReferenceValue, isArrayLikeValue, type FormulaReferenceBounds} from '../../reference-value';
import {evaluateResult, evaluateReferenceResult} from '../../evaluator';
import type {EvalContext} from '../../eval-context';
import {parse} from '../../parser';
import {tokenize} from '../../tokenizer';
const bounds = {sheet: 'Source', startRow: 0, startCol: 0, height: 3, width: 1};
const values = [10, 20, 30].map(n => [numeric.fromNumber(n)]);

it('identifies and selects geometry without reads, then materializes only the consumed cells', () => {
  const reads: FormulaReferenceBounds[] = [];
  const reference = createDeferredReferenceValue(bounds, target => {
    reads.push({...target}); return values.slice(target.startRow, target.startRow + target.height);
  });
  expect(isReferenceValue(reference)).toBe(true); expect(isArrayLikeValue(reference)).toBe(true);
  const selected = selectReferenceCell(reference, 1, 0);
  expect(createDeferredReferenceValue(reference, () => values).startRow).toBe(0);
  const union = createDeferredMultiAreaReferenceValue([reference, selected]);
  expect(union.height).toBe(4); expect(union.areas).toHaveLength(2); expect(reads).toEqual([]);
  expect(selected.values).toEqual([[numeric.fromNumber(20)]]);
  expect(selected.values).toEqual([[numeric.fromNumber(20)]]);
  expect(reads).toEqual([{...bounds, startRow: 1, height: 1}]);
  // A partial read must never masquerade as the source's full materialization.
  expect(reference.values).toEqual(values);
  expect(reads).toEqual([{...bounds, startRow: 1, height: 1}, bounds]);
  expect(selectReferenceCell(reference, 2, 0).values).toEqual([[numeric.fromNumber(30)]]);
  expect(reads).toHaveLength(2); expect(union.values).toEqual([...values, [numeric.fromNumber(20)]]);
});
it('does not install a successful cache after a failed full read', () => {
  let fail = true;
  const reads: FormulaReferenceBounds[] = [];
  const reference = createDeferredReferenceValue(bounds, target => {
    reads.push({...target}); if (fail) throw Error('read limit');
    return values.slice(target.startRow, target.startRow + target.height);
  });
  expect(() => reference.values).toThrow('read limit'); fail = false;
  expect(selectReferenceCell(reference, 1, 0).values).toEqual([[numeric.fromNumber(20)]]);
  expect(reference.values).toEqual(values); expect(reference.values).toEqual(values);
  expect(reads).toEqual([bounds, {...bounds, startRow: 1, height: 1}, bounds]);
});
it('rejects invalid bounds and selections before any read', () => {
  const reads: FormulaReferenceBounds[] = [], read = (b: FormulaReferenceBounds) => {reads.push(b); return values;};
  expect(() => createDeferredReferenceValue({...bounds, height: 0}, read)).toThrow('Invalid reference bounds');
  expect(() => createDeferredReferenceValue({...bounds, startRow: 1_048_575}, read)).toThrow('Invalid reference bounds');
  const reference = createDeferredReferenceValue(bounds, read);
  expect(() => selectReferenceCell(reference, 3, 0)).toThrow('Invalid reference selection');
  expect(() => selectReferenceCell(reference, -1, 0)).toThrow('Invalid reference selection'); expect(reads).toEqual([]);
});
it('identifies colon/union geometry separately from actual value arrays', () => {
  const reads: string[] = [];
  const ctx: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numeric), currentSheet: 'Source', currentCell: {row: 1, col: 3}, numeric,
    getCellValue: () => {throw Error('unexpected scalar read');}, getRangeValues: (sheet, top, left, bottom, right) => {
      reads.push(`${sheet}:${top},${left}:${bottom},${right}`); return values.slice(top, bottom + 1);
    }};
  const selected = evaluateResult(parse(tokenize('@A1:A3')), ctx).value;
  expect(isReferenceValue(selected)).toBe(true); expect(reads).toEqual([]);
  if (!isReferenceValue(selected)) throw Error('Expected reference');
  expect(selected.values).toEqual([[numeric.fromNumber(20)]]); expect(reads).toEqual(['Source:1,0:1,0']); reads.length = 0;
  const colon = evaluateReferenceResult(parse(tokenize('A1:A2:A3')), ctx).value;
  expect(isReferenceValue(colon) && colon.height).toBe(3); expect(reads).toEqual([]);
  expect(evaluateResult(parse(tokenize('@(A1,A3)')), ctx).value).toMatchObject({type: ErrorType.VALUE}); expect(reads).toEqual([]);
  expect(evaluateResult(parse(tokenize('@(A1:A3+0)')), ctx).value).toEqual(numeric.fromNumber(10));
  expect(reads).toEqual(['Source:0,0:2,0']);
});
