import {expect, it} from "vitest";
import {buildDateSerial, getSerialDateParts, parseTemporalInput, formatTemporalInput, formatTemporalDisplay, getSerialEntryDateParts, getSerialWeekday, daysInMonth, excelDaysInMonth} from "../temporal";

it.each([
  [-2, 1899, 12, 29], [-1, 1899, 12, 30], [0, 1900, 1, 0],
  [1, 1900, 1, 1], [2, 1900, 1, 2], [31, 1900, 1, 31],
  [59, 1900, 2, 28], [60, 1900, 2, 29], [61, 1900, 3, 1],
  [62, 1900, 3, 2], [366, 1900, 12, 31], [45000, 2023, 3, 15],
])("Excel fields and reverse mapping for serial %s", (serial, year, month, day) => {
  expect(getSerialDateParts(serial)).toEqual({year, month, day, hours24: 0, minutes: 0, seconds: 0});
  expect(buildDateSerial(year, month, day)).toBe(serial);
});

it.each([
  [1900, 1, 1, 1], [1900, 2, 28, 59], [1900, 2, 29, 60], [1900, 2, 30, 61],
  [1900, 3, 0, 60], [1900, 3, 1, 61], [1900, 1, 0, 0], [1900, 1, -1, -1],
  [1899, 12, 31, 0], [1899, 12, 30, -1], [1900, 13, 1, 367], [2024, 1, 1, 45292],
  [1901, -9, 0, 60], [0, 1, 1, -693960],
])("normalizes Excel date fields %s/%s/%s", (year, month, day, serial) => {
  expect(buildDateSerial(year, month, day)).toBe(serial);
});

it.each([
  ['1/1/1900', 1], ['2/28/1900', 59], ['2/29/1900', 60], ['1900-02-29', 60],
  ['29-Feb-1900', 60], ['0001-01-01', -693594], ['12/31/1899', 0], ['12/30/1899', -1], ['1/1/1899', -364],
])("accepts Excel entry and pre-1900 extension %s", (text, serialNumber) => {
  expect(parseTemporalInput(text, 'en-US')).toMatchObject({kind: 'date', serialNumber});
});
it.each(['1/0/1900', '0/1/1900', 'Jan 0, 1900', '2/30/1900', '2/29/1901'])
('rejects invalid date spelling %s', text => expect(parseTemporalInput(text, 'en-US')).toBeNull());

it('separates regional day-zero display from reparsable entry under explicit date order', () => {
  expect(formatTemporalDisplay(0, 'date', 'en-US', 'dmy')).toBe('0/1/1900');
  expect(formatTemporalInput(0, 'date', 'en-US', 'dmy')).toBe('31/12/1899');
  expect(parseTemporalInput(formatTemporalInput(0, 'date', 'en-US', 'dmy'), 'en-US', 'dmy'))
    .toEqual({kind: 'date', serialNumber: 0, shape: {kind: 'date-numeric'}});
});

it.each([
  [-2, 1899, 12, 29], [-1, 1899, 12, 30], [0, 1899, 12, 31],
  [1, 1900, 1, 1], [2, 1900, 1, 2], [31, 1900, 1, 31],
  [59, 1900, 2, 28], [60, 1900, 2, 29], [61, 1900, 3, 1],
  [62, 1900, 3, 2], [366, 1900, 12, 31], [45000, 2023, 3, 15],
])('entry fields round-trip serial %s', (serial, year, month, day) => {
  expect(getSerialEntryDateParts(serial)).toEqual({year, month, day, hours24: 0, minutes: 0, seconds: 0});
  expect(parseTemporalInput(formatTemporalInput(serial, 'date', 'en-US'), 'en-US')?.serialNumber).toBe(serial);
});
it.each([[0, 6], [1, 0], [59, 2], [60, 3], [61, 4], [-1, 5], [-0.25, 5], [-7.25, 5], [59.999999, 3]])
('serial weekday for %s', (serial, weekday) => expect(getSerialWeekday(serial)).toBe(weekday));
it('distinguishes real and Excel month lengths', () => {
  expect(daysInMonth(1900, 2)).toBe(28);
  expect(excelDaysInMonth(1900, 2)).toBe(29);
  expect(daysInMonth(2000, 2)).toBe(29);
  expect(excelDaysInMonth(1901, 2)).toBe(28);
});
