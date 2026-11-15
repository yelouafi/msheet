import {expect, it} from 'vitest';
import {numberBackend} from '@msheet/core/numeric';
import type {Worksheet} from '@msheet/core/types';
import {resolveValueConversion} from '@msheet/formula/coercion';
import {getConditionalFormatPatch, normalizeConditionalFormatRule} from '../index';
it.each([
  ['1900-01-01T12:00:00Z', 'thisWeek', [false, true, true, true, false, false, false]],
  ['1900-02-28T12:00:00Z', 'thisMonth', [false, false, false, false, true, true, false]],
] as const)('CF %s %s uses Excel serial weekdays and month fields', (time, operator, expected) => {
  const values = [0, 1, 6, 7, 59, 60, 61];
  const rule = normalizeConditionalFormatRule({id: 'early', ranges: [{start: {row: 0, col: 0}, end: {row: 6, col: 0}}], condition: {type: 'date', operator}, format: {bold: true}}, 0);
  if (!rule) throw Error('Expected date rule');
  const sheet: Worksheet = {id: 's', name: 'Generated', cells: Object.fromEntries(values.map((value, row) => [`${row},0`, {input: '', value: numberBackend.fromNumber(value)}])), borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {}, conditionalFormats: [rule]};
  expect(Object.keys(sheet.cells)).toHaveLength(7);
  expect(sheet.conditionalFormats).toHaveLength(1);
  expect(values.map((_, row) => getConditionalFormatPatch(sheet, {row, col: 0}, {clock: {time: Date.parse(time), timeZoneOffsetMinutes: 0}, conversion: resolveValueConversion({locale: 'en-US'}, numberBackend)})?.bold === true)).toEqual(expected);
});
