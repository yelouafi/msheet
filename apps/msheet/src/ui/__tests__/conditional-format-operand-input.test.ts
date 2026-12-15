import {expect, it} from 'vitest';
import {dateInputValueFromSerial, parseDateInputValue} from '../conditional-format-operand-input';
it.each([[0, '1899-12-31'], [1, '1900-01-01'], [59, '1900-02-28'], [60, '1900-02-29'], [61, '1900-03-01'], [-1, '1899-12-30']] as const)
('CF date input round-trips serial %s', (serial, text) => {
  expect(dateInputValueFromSerial(serial)).toBe(text);
  expect(parseDateInputValue(text)).toBe(serial);
});
it.each(['1900-01-00', '1900-02-30', '1901-02-29', '0000-01-01', '0099-01-01'])('CF rejects invalid date %s', text => expect(parseDateInputValue(text)).toBeNull());
