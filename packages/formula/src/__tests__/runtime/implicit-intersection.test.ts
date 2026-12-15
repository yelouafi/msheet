import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import {expect, it} from 'vitest';
import {numberBackend as numeric} from '@msheet/core/numeric';
import {ErrorType, SpreadsheetError} from '@msheet/core/errors';
import type {EvalContext} from '../../eval-context';
import {evaluateResult} from '../../evaluator';
import {parse} from '../../parser';
import {tokenize} from '../../tokenizer';
import {createArrayValue, createReferenceValue, formulaResult} from '../../reference-value';

it('projects the selected reference and its hyperlink presentation while preserving blank identity', () => {
  const reference = createReferenceValue({sheet: 'Source', startRow: 0, startCol: 0, height: 3, width: 1,
    values: [[new SpreadsheetError(ErrorType.DIV0)], [null], [numeric.fromNumber(33)]]});
  const ctx: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numeric), numeric, currentSheet: 'Report', currentCell: {row: 1, col: 3},
    getCellValue: () => null, getRangeValues: () => [], resultNames: {X: {kind: 'evaluation', value: reference, hyperlinkTargets: [['bad'], ['https://example.com'], ['other']]}}};
  const evaluate = () => evaluateResult(parse(tokenize('@x')), ctx);
  expect(evaluate()).toEqual({kind: 'evaluation', value: createReferenceValue({sheet: 'Source', startRow: 1, startCol: 0, height: 1, width: 1, values: [[null]]}), hyperlinkTargets: [['https://example.com']]});
  ctx.resultNames = {X: {kind: 'evaluation', value: createArrayValue({height: 2, width: 1, values: [['first'], ['second']]}), hyperlinkTargets: [['https://first.example'], ['https://second.example']]}};
  expect(evaluate()).toEqual({kind: 'evaluation', value: 'first', hyperlinkTargets: [['https://first.example']]});
  ctx.resultNames = {X: formulaResult(reference)}; ctx.currentCell = undefined;
  expect(evaluate().value).toMatchObject({type: ErrorType.VALUE});
  ctx.resultNames = {X: formulaResult(createReferenceValue({...reference, height: 1, values: [[null]]}))};
  expect(evaluate().value).toMatchObject({kind: 'reference', height: 1, values: [[null]]});
});
