import {expect, it} from "vitest";
import {formatCellDisplay, formatCellScalarValue, stepDisplayFormatFractionDigits} from "../display-format";

it.each([
  ['0.0" item 0"', 12.5, '12.5 item 0'],
  ['"0% E#?,."0.00', 12.5, '0% E#?,.12.50'],
  ['0.0"%"', 12.5, '12.5%'],
  ['0.0%" item 0"', 0.125, '12.5% item 0'],
  ['0.0\\0', 12.5, '12.50'],
  ['0.0" a""0"', 12.5, '12.5 a"0'],
  ['0.0E+00" E0"', 12.5, '1.3E+01 E0'],
  ['# ?/?" item 0"', 1.5, '1 1/2 item 0'],
  ['"id0 "0.0', -12.5, '-id0 12.5'],
  ['0.0;[Red]"loss0 "0.0', -12.5, 'loss0 12.5'],
  // Excel 16.114, 2026-10-20: escaped spaces and _ padding remain visible.
  ['#,##0.00_ ;[Red]\\-#,##0.00\\ ', -296.49, '-296.49 '],
  ['#,##0.00_ ;[Red]\\-#,##0.00\\ ', 1347.56, '1,347.56 '],
  ['#,##0.00_ ;[Red]\\-#,##0.00\\ ', 0, '0.00 '],
  [' 0.0 ', 12.5, ' 12.5 '],
  ['0.0\\ ', 12.5, '12.5 '],
  ['0.0" "', 12.5, '12.5 '],
] as const)("preserves numeric-format literal affixes in %s", (displayFormat, value, expected) => {
  expect(formatCellScalarValue({kind: "number", value}, {displayFormat}, "en-US")).toBe(expected);
});

it("preserves fourth-section text whitespace, colors and localized numeric separators", () => {
  const pattern = '0.0;[Red]\\-0.0\\ ;"zero";" "@" "';
  expect(formatCellScalarValue('hello', {displayFormat: pattern}, 'en-US')).toBe(' hello ');
  expect(formatCellScalarValue({kind: 'number', value: 0}, {displayFormat: pattern}, 'en-US')).toBe('zero');
  expect(formatCellDisplay({input: '-296.49', value: {kind: 'number', value: -296.49},
    format: {displayFormat: '#,##0.00_ ;[Red]\\-#,##0.00\\ '}}, 'fr-FR', 'browser', ',', '.'))
    .toEqual({text: '-296,49 ', color: '#ff0000'});
});

it("keeps leading literal spaces with color/condition directives and decimal stepping", () => {
  // Excel 16.114, 2026-10-20 moves metadata before the leading literal space.
  const pattern = ' [Red]0.0 ';
  const cell = {input: '12.5', value: {kind: 'number' as const, value: 12.5}};
  expect(formatCellDisplay({...cell, format: {displayFormat: pattern}}, 'en-US')).toEqual({text: ' 12.5 ', color: '#ff0000'});
  const stepped = stepDisplayFormatFractionDigits(pattern, 1);
  expect(formatCellDisplay({...cell, format: {displayFormat: stepped}}, 'en-US')).toEqual({text: ' 12.50 ', color: '#ff0000'});
  expect(formatCellScalarValue(cell.value, {displayFormat: ' [>10]0.0 ;0.00'}, 'en-US')).toBe(' 12.5 ');
  expect(formatCellScalarValue({kind: 'number', value: 2}, {displayFormat: ' [>10]0.0 ;0.00'}, 'en-US')).toBe('2.00');
});

it.each([undefined, '', '   ', '\t\n'])("keeps the automatic fallback for blank format %s", displayFormat => {
  expect(formatCellScalarValue({kind: 'number', value: 12.5}, {displayFormat}, 'en-US')).toBe('12.5');
  expect(formatCellScalarValue('hello', {displayFormat}, 'en-US')).toBe('hello');
});

it("retains whitespace and section colors while increasing and decreasing decimal places", () => {
  const original = '#,##0.00_ ;[Red]\\-#,##0.00\\ ';
  const increased = stepDisplayFormatFractionDigits(original, 1);
  const decreased = stepDisplayFormatFractionDigits(increased, -1);
  expect(formatCellDisplay({input: '-296.49', value: {kind: 'number', value: -296.49}, format: {displayFormat: increased}}, 'en-US'))
    .toEqual({text: '-296.490 ', color: '#ff0000'});
  expect(formatCellScalarValue({kind: 'number', value: 1347.56}, {displayFormat: increased}, 'en-US')).toBe('1,347.560 ');
  expect(formatCellDisplay({input: '-296.49', value: {kind: 'number', value: -296.49}, format: {displayFormat: decreased}}, 'en-US'))
    .toEqual({text: '-296.49 ', color: '#ff0000'});
});

it("preserves literal meaning while changing decimal places", () => {
  const original = '"id0 "0.0" item 0"';
  const next = stepDisplayFormatFractionDigits(original, 1);
  expect(formatCellScalarValue({kind: "number", value: 12.5}, {displayFormat: next}, "en-US")).toBe('id0 12.50 item 0');
});
