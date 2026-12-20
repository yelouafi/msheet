import {expect, it} from "vitest";
import {formatCellDisplay} from "../display-format";

it('displays large cell values as grouped plain digits', () => {
  expect(formatCellDisplay({input: '1.234E21', value: {kind: 'number', value: 1.234e21},
    format: {displayFormat: '#,##0.00'}}, 'en-US'))
    .toEqual({text: '1,234,000,000,000,000,000,000.00'});
});

it.each([
  ['#;#;#', 0, ''],
  ['0;-0;"-"??', 0, '-  '],
  ['#,##0;-#,##0;"-"??', 0, '-  '],
  ['0;-0', -0.4, '-0'],
  ['0;(0)', -0.4, '(0)'],
  // Fill metadata leaves all existing padding text unchanged.
  // Pin all remaining text, including _ padding and the two ? spaces.
  ['_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-', 0, ' -   '],
  ['_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-', 1234.5, ' 1,234.50 '],
  ['_-* #,##0.00_-;-* #,##0.00_-;_-* "-"??_-;_-@_-', -0.001, '-0.00 '],
] as const)('renders selected section %s / %s as <%s>', (displayFormat, value, text) => {
  expect(formatCellDisplay({input: String(value), value: {kind: 'number', value}, format: {displayFormat}}, 'en-US'))
    .toEqual(displayFormat.includes("*") ? {text, fill: {char: " ", index: 1}} : {text});
});
