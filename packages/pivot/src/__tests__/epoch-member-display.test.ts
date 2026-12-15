import {expect, it} from 'vitest';
import {numberBackend} from '@msheet/core/numeric';
import {formatPivotMemberValue} from '../member-display';
it.each([[0, '1/0/1900'], [1, '1/1/1900'], [60, '2/29/1900']] as const)
('pivot member labels use display calendar for %s', (serial, expected) => {
  expect(formatPivotMemberValue(numberBackend.fromNumber(serial), numberBackend, {id: 'date', name: 'Date', kind: 'date'}, {locale: 'en-US'})).toBe(expected);
});

it.each([
  ['fr-FR', 'date', 45293, '2/1/2024'],
  ['en-US', 'date-time', 45293.5625, '1/2/2024 1:30:00 PM'],
  ['en-US', 'time', 0.5625, '1:30:00 PM'],
] as const)('retains canonical pivot fallback spelling for modern %s %s', (locale, kind, serial, expected) => {
  const field = {id: 'date', name: 'Date', kind};
  expect(formatPivotMemberValue(numberBackend.fromNumber(serial), numberBackend, field, {locale})).toBe(expected);
  expect(formatPivotMemberValue(numberBackend.fromNumber(serial), numberBackend, field, {locale, dateOrderPreference: 'browser'})).toBe(expected);
});
