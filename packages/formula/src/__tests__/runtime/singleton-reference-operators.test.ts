import {captureEvaluationClock} from "@msheet/core/temporal";
import {resolveValueConversion} from "../../coercion";
import {expect, it} from 'vitest';
import {numberBackend as numeric} from '@msheet/core/numeric';
import {ErrorType, SpreadsheetError} from '@msheet/core/errors';
import type {CellValue} from '@msheet/core/types';
import type {EvalContext} from '../../eval-context';
import {compileScalarInstructions, evaluate, evaluateResult, evaluateScalarInstructions, type ScalarInstruction} from '../../evaluator';
import {createFormulaFunctionRegistry} from '../../function-registry';
import {createArrayValue} from '../../reference-value';
import {parse} from '../../parser';
import {tokenize} from '../../tokenizer';

const values = [[1.4, 'ab'], [2.4, 'cd'], [3.4, 'ef'], [4.4, 'gh'], [5.4, 'ij']];
const ctx: EvalContext = {clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), conversion: resolveValueConversion({locale:"en-US"}, numeric), numeric, currentSheet: 'S', currentCell: {row: 2, col: 5},
  getCellValue: (_sheet, row, col) => {const value = values[row]?.[col]; return typeof value === 'number' ? numeric.fromNumber(value) : value ?? null;},
  getRangeValues: (_sheet, top, left, bottom, right) => Array.from({length: bottom - top + 1}, (_, row) =>
    Array.from({length: right - left + 1}, (_, col) => ctx.getCellValue('S', top + row, left + col)))};

it.each([
  ['@(A1:A5)>2', true], ['A3:A3>2', true], ['2<@(A1:A5)', true],
  ['@(A1:A5)*2', {kind: 'number', value: 6.8}], ['"x"&@(B1:B5)', 'xef'],
  ['-@(A1:A5)', {kind: 'number', value: -3.4}], ['+@(A1:A5)', {kind: 'number', value: 3.4}],
  ['@(A1:A5)%', {kind: 'number', value: 0.034}],
])('uses a scalar singleton reference operand in evaluate: %s', (source, expected) => {
  expect(evaluate(parse(tokenize(source)), ctx)).toStrictEqual(expected);
});

// @ syntax uses the interpreter fallback. The compiled scalar path receives
// the same singleton geometry from range/function operands, without adding @ instructions.
const parameters = {numbers: [2, 0, 2, 1, 0, 0, 4, 0], texts: ['2', 'x'], numberStart: 0, textStart: 0};
const a: ScalarInstruction = {type: 'range', start: {row: 0, col: 1, sheet: undefined}, end: {row: 0, col: 1, sheet: undefined}};
const b: ScalarInstruction = {type: 'range', start: {row: 2, col: 3, sheet: undefined}, end: {row: 2, col: 3, sheet: undefined}};
const two: ScalarInstruction = {type: 'number', literal: 0};
it.each([
  [{type: 'binaryOp', op: '>', left: a, right: two}, true],
  [{type: 'binaryOp', op: '<', left: two, right: a}, true],
  [{type: 'binaryOp', op: '*', left: a, right: two}, {kind: 'number', value: 6.8}],
  [{type: 'binaryOp', op: '&', left: {type: 'string', value: 1}, right: b}, 'xef'],
  [{type: 'unaryOp', op: '-', operand: a}, {kind: 'number', value: -3.4}],
  [{type: 'unaryOp', op: '+', operand: a}, {kind: 'number', value: 3.4}],
  [{type: 'postfixOp', operand: a}, {kind: 'number', value: 0.034}],
] satisfies [ScalarInstruction, unknown][])('uses scalar singleton reference operands in compiled scalar instructions: %j', (plan, expected) => {
  expect(compileScalarInstructions(plan)(parameters, ctx)).toStrictEqual(expected);
});

it('keeps a past-extent singleton reference scalar in interpreted and compiled operators', () => {
  const tailCtx: EvalContext = {...ctx, getRangeExtent: () => 4, resources: {reserveTail: () => {}}};
  const plan: ScalarInstruction = {type: 'binaryOp', op: '>', left: a, right: {type: 'number', literal: 0}};
  expect(evaluate(parse(tokenize('A10:A10>0')), tailCtx)).toBe(false);
  expect(compileScalarInstructions(plan)({...parameters, numbers: [9, 0], texts: ['0']}, tailCtx)).toBe(false);
});

it('lifts a singleton reference with a larger range but preserves singleton value arrays', () => {
  const expected = {kind: 'array', height: 5, width: 1, values: [
    [{kind: 'number', value: 4.8}], [{kind: 'number', value: 5.8}], [{kind: 'number', value: 6.8}],
    [{kind: 'number', value: 7.800000000000001}], [{kind: 'number', value: 8.8}],
  ]};
  expect(evaluate(parse(tokenize('A3:A3+A1:A5')), ctx)).toStrictEqual(expected);
  const range: ScalarInstruction = {type: 'range', start: {row: 4, col: 5, sheet: undefined}, end: {row: 6, col: 7, sheet: undefined}};
  expect(compileScalarInstructions({type: 'binaryOp', op: '+', left: a, right: range})(parameters, ctx)).toStrictEqual(expected);
  expect(evaluate(parse(tokenize('{1}*1')), ctx)).toStrictEqual({kind: 'array', height: 1, width: 1, values: [[{kind: 'number', value: 1}]]});
  const arrayCtx: EvalContext = {...ctx, getCellValue: () => createArrayValue({height: 1, width: 1, values: [[numeric.fromNumber(1)]]}) as unknown as CellValue};
  expect(compileScalarInstructions({type: 'binaryOp', op: '*', left: {type: 'cellRef', row: 0, col: 1, sheet: undefined}, right: two})
    (parameters, arrayCtx)).toStrictEqual({kind: 'array', height: 1, width: 1, values: [[{kind: 'number', value: 2}]]});
});

it('preserves hyperlink presentation when concatenating a selected reference', () => {
  const linked: EvalContext = {...ctx, resultNames: {LINK: {kind: 'evaluation', value: 'label', hyperlinkTargets: [['https://example.com/']]}}};
  expect(evaluateResult(parse(tokenize('LINK&@(B1:B5)')), linked)).toStrictEqual({kind: 'evaluation', value: 'labelef', hyperlinkTargets: [['https://example.com/ef']]});
  expect(evaluateResult(parse(tokenize('@(A1:A5)')), ctx).value).toStrictEqual({kind: 'reference', sheet: 'S', startRow: 2, startCol: 0, height: 1, width: 1, values: [[{kind: 'number', value: 3.4}]]});
});

it('propagates singleton reference errors like direct cells through comparisons and concatenation', () => {
  const error = new SpreadsheetError(ErrorType.SPILL);
  const errorCtx: EvalContext = {...ctx, getCellValue: () => error, getRangeValues: (_sheet, top, left, bottom, right) =>
    Array.from({length: bottom - top + 1}, () => Array.from({length: right - left + 1}, () => error))};
  for (const source of ['A3:A3>0', '0<@(A1:A5)', '"x"&@(A1:A5)', '@(A1:A5)&"x"']) {
    expect(evaluate(parse(tokenize(source)), errorCtx), source).toStrictEqual(new SpreadsheetError(ErrorType.SPILL));
  }
  for (const plan of [
    {type: 'binaryOp', op: '>', left: a, right: two},
    {type: 'binaryOp', op: '<', left: two, right: a},
    {type: 'binaryOp', op: '&', left: {type: 'string', value: 1}, right: a},
    {type: 'binaryOp', op: '&', left: a, right: {type: 'string', value: 1}},
  ] satisfies ScalarInstruction[]) {
    expect(compileScalarInstructions(plan)(parameters, errorCtx)).toStrictEqual(new SpreadsheetError(ErrorType.SPILL));
  }
});

it.each(['+', '&', '='])('preserves left #N/A precedence over right #DIV/0! for %s', op => {
  const errorCtx: EvalContext = {...ctx, getCellValue: () => new SpreadsheetError(ErrorType.NA),
    getRangeValues: (_sheet, top, left, bottom, right) => Array.from({length: bottom - top + 1}, () =>
      Array.from({length: right - left + 1}, () => new SpreadsheetError(ErrorType.NA)))};
  const selected = () => evaluate(parse(tokenize('@(A1:A5)')), errorCtx);
  // @ syntax falls back to the interpreter. A compiled function operand can
  // return that same selected reference without changing its identity.
  const compiledCtx: EvalContext = {...errorCtx, functionRegistry: createFormulaFunctionRegistry([{functions: [{
    id: 'selected', canonicalName: 'SELECTED', category: 'test', impl: selected,
    compiledCall: {implementation: selected, execute: selected},
  }]}])};
  const operands: [string, ScalarInstruction][] = [
    ['A1', {type: 'cellRef', row: 0, col: 0, sheet: undefined}],
    ['A1:A1', {type: 'range', start: {row: 0, col: 0, sheet: undefined}, end: {row: 0, col: 0, sheet: undefined}}],
    ['@(A1:A5)', {type: 'functionCall', functionId: 'selected', sourceName: 'SELECTED', args: []}],
  ];
  const right: ScalarInstruction = {type: 'binaryOp', op: '/', left: {type: 'number', literal: 0}, right: {type: 'number', literal: 1}};
  const params = {numbers: [0], texts: ['1', '0'], numberStart: 0, textStart: 0};
  expect(operands).toHaveLength(3);
  for (const [source, left] of operands) {
    expect.soft(evaluate(parse(tokenize(`${source}${op}1/0`)), errorCtx), source).toStrictEqual(new SpreadsheetError(ErrorType.NA));
    const plan: ScalarInstruction = {type: 'binaryOp', op, left, right};
    expect.soft(compileScalarInstructions(plan)(params, compiledCtx), source).toStrictEqual(new SpreadsheetError(ErrorType.NA));
    expect.soft(evaluateScalarInstructions(plan, params, compiledCtx), source).toStrictEqual(new SpreadsheetError(ErrorType.NA));
  }
});

it.each([
  ['A1:C1+1', 'binary', [{kind: 'number', value: 2}, {kind: 'number', value: 3}, {kind: 'number', value: 4}]],
  ['+A1:C1', '+', [{kind: 'number', value: 1}, {kind: 'number', value: 2}, {kind: 'number', value: 3}]],
  ['-A1:C1', '-', [{kind: 'number', value: -1}, {kind: 'number', value: -2}, {kind: 'number', value: -3}]],
  ['A1:C1%', '%', [{kind: 'number', value: 0.01}, {kind: 'number', value: 0.02}, {kind: 'number', value: 0.03}]],
] as const)('preserves horizontal reference shape in interpreted and compiled operators: %s', (source, op, row) => {
  const horizontalCtx: EvalContext = {...ctx,
    getCellValue: (_sheet, _row, col) => numeric.fromNumber([1, 2, 3][col]),
    getRangeValues: () => [[numeric.fromNumber(1), numeric.fromNumber(2), numeric.fromNumber(3)]]};
  const range: ScalarInstruction = {type: 'range', start: {row: 0, col: 0, sheet: undefined}, end: {row: 0, col: 1, sheet: undefined}};
  const plan: ScalarInstruction = op === 'binary' ? {type: 'binaryOp', op: '+', left: range, right: {type: 'number', literal: 0}}
    : op === '%' ? {type: 'postfixOp', operand: range} : {type: 'unaryOp', op, operand: range};
  const expected = {kind: 'array', height: 1, width: 3, values: [row]};
  expect(evaluate(parse(tokenize(source)), horizontalCtx)).toStrictEqual(expected);
  expect(compileScalarInstructions(plan)({numbers: [0, 2], texts: ['1'], numberStart: 0, textStart: 0}, horizontalCtx)).toStrictEqual(expected);
});

it.each([
  ['+{1}', '+', 1], ['-{1}', '-', -1], ['{1}%', '%', 0.01],
] as const)('preserves singleton value-array shape in interpreted and compiled operators: %s', (source, op, value) => {
  const arrayCtx: EvalContext = {...ctx, getCellValue: () => createArrayValue({height: 1, width: 1,
    values: [[numeric.fromNumber(1)]]}) as unknown as CellValue};
  const operand: ScalarInstruction = {type: 'cellRef', row: 0, col: 1, sheet: undefined};
  const plan: ScalarInstruction = op === '%' ? {type: 'postfixOp', operand} : {type: 'unaryOp', op, operand};
  const expected = {kind: 'array', height: 1, width: 1, values: [[{kind: 'number', value}]]};
  expect(evaluate(parse(tokenize(source)), ctx)).toStrictEqual(expected);
  expect(compileScalarInstructions(plan)(parameters, arrayCtx)).toStrictEqual(expected);
});
