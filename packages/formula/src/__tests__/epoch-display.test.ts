import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {formatTemporalDisplay} from "@msheet/core/temporal";
import {formatCellScalarValue, formatCellDisplay} from "../display-format";

it.each([
  [0, 'm/d/yyyy', '1/0/1900'], [0, 'dddd', 'Saturday'], [0, 'mmmm', 'January'],
  [0, 'yyyy', '1900'], [0, 'yy', '00'], [0, 'd', '0'], [0, 'd-mmm-yy', '0-Jan-00'],
  [0, 'mmm d, yyyy', 'Jan 0, 1900'], [0, 'dd/mm/yyyy', '00/01/1900'],
  [0, 'dddd, mmmm dd, yyyy', 'Saturday, January 00, 1900'],
  [0, 'yyyy-mm-dd hh:mm:ss', '1900-01-00 00:00:00'],
  [0.5, 'ddd d mmm yyyy h:mm AM/PM', 'Sat 0 Jan 1900 12:00 PM'], [0.25, '[h]:mm:ss', '6:00:00'],
  [1, 'm/d/yyyy', '1/1/1900'], [1, 'dddd', 'Sunday'],
  [1, 'dddd, mmmm dd, yyyy', 'Sunday, January 01, 1900'], [1.25, 'm/d/yyyy', '1/1/1900'],
  [2, 'm/d/yyyy', '1/2/1900'], [2, 'dddd', 'Monday'],
  [28, 'm/d/yyyy', '1/28/1900'], [28, 'dddd', 'Saturday'],
  [59, 'm/d/yyyy', '2/28/1900'], [59, 'dddd', 'Tuesday'], [59, 'mmmmm', 'F'],
  [60, 'm/d/yyyy', '2/29/1900'], [60, 'dddd', 'Wednesday'],
  [60, 'mmm d, yyyy', 'Feb 29, 1900'], [60, 'd-mmm-yy', '29-Feb-00'],
  [60, '[$-fr-FR]dddd d mmmm yyyy', 'mercredi 29 février 1900'],
  [60.75, 'ddd d mmm yyyy h:mm AM/PM', 'Wed 29 Feb 1900 6:00 PM'],
  [60.75, 'yyyy-mm-dd hh:mm:ss', '1900-02-29 18:00:00'],
  [61, 'm/d/yyyy', '3/1/1900'], [61, 'dddd', 'Thursday'],
  [0, '[$-fr-FR]dddd d mmmm yyyy', 'samedi 0 janvier 1900'],
  [59.9999999, 'm/d/yyyy', '2/29/1900'], [-1, 'm/d/yyyy dddd', '12/30/1899 Friday'],
])('literal Excel display %s under %s', (serial, displayFormat, expected) => {
  expect(formatCellScalarValue(numberBackend.fromNumber(serial), {displayFormat}, 'en-US', '', '', 'text')).toBe(expected);
});

it.each([
  ['en-US', 0, '1/0/1900', '1/0/1900 0:00'], ['en-US', 1, '1/1/1900', '1/1/1900 0:00'],
  ['en-US', 60.75, '2/29/1900', '2/29/1900 18:00'],
  ['fr-FR', 0, '00/01/1900', '00/01/1900 0:00'], ['fr-FR', 1, '01/01/1900', '01/01/1900 0:00'],
  ['fr-FR', 60.75, '29/02/1900', '29/02/1900 18:00'],
] as const)('regional Excel display in %s at %s', (locale, serial, date, dateTime) => {
  const value = numberBackend.fromNumber(serial);
  expect(formatCellScalarValue(value, {displayFormat: 'm/d/yy'}, locale)).toBe(date);
  expect(formatCellScalarValue(value, {displayFormat: 'm/d/yy h:mm'}, locale)).toBe(dateTime);
});
it('regional day-zero respects explicit date order in both cell APIs', () => {
  const cell = {input: '0', value: numberBackend.fromNumber(0), format: {displayFormat: 'm/d/yy'}};
  expect(formatCellDisplay(cell, 'en-US', 'dmy')).toEqual({text: '0/1/1900'});
  expect(formatCellScalarValue(cell.value, cell.format, 'en-US', '', '', 'cell', 'ymd')).toBe('1900/01/00');
});

it.each(['en-US', 'en-GB', 'fr-FR', 'de-DE', 'ja-JP', 'ar-EG'])
('regional outputs from 61 onwards match the independent old Intl derivation in %s', locale => {
  const serials = [61, 62, 366, 367, 45000.75, 2958465];
  expect(serials).toHaveLength(6);
  for (const s of serials) for (const kind of ['date', 'date-time'] as const) {
    const oldDate = new Date(Date.UTC(1899, 11, 30) + s * 86400000);
    const options: Intl.DateTimeFormatOptions = {year: 'numeric', month: 'numeric', day: 'numeric', timeZone: 'UTC',
      ...(kind === 'date-time' ? {hour: 'numeric', minute: '2-digit', second: '2-digit'} as const : {})};
    expect(formatTemporalDisplay(s, kind, locale)).toBe(new Intl.DateTimeFormat(locale, options).format(oldDate));
  }
});
it('pins modern regional literal regressions', () => {
  expect(formatTemporalDisplay(61, 'date', 'en-US')).toBe('3/1/1900');
  expect(formatTemporalDisplay(45000.75, 'date-time', 'fr-FR')).toBe('15/03/2023 18:00:00');
  expect(formatTemporalDisplay(2958465, 'date', 'en-GB')).toBe('31/12/9999');
});
it('retains literal month-name fallback outside the host date range', () => {
  // Out-of-range literal date display is a known gap; Excel shows ####.
  expect(() => formatCellScalarValue(numberBackend.fromNumber(1000000000), {displayFormat: 'mmmmm'}, 'en-US', '', '', 'text')).not.toThrow();
});

// Literal oracles for the all-years name changes; workbook locale is deliberately French.
it.each([
  [45292, '[$-fr-FR]mmmm', 'janvier'], [45323, '[$-fr-FR]mmmm', 'février'],
  [45352, '[$-fr-FR]mmmm', 'mars'], [45383, '[$-fr-FR]mmmm', 'avril'],
  [45413, '[$-fr-FR]mmmm', 'mai'], [45444, '[$-fr-FR]mmmm', 'juin'],
  [45474, '[$-fr-FR]mmmm', 'juillet'], [45505, '[$-fr-FR]mmmm', 'août'],
  [45536, '[$-fr-FR]mmmm', 'septembre'], [45566, '[$-fr-FR]mmmm', 'octobre'],
  [45597, '[$-fr-FR]mmmm', 'novembre'], [45627, '[$-fr-FR]mmmm', 'décembre'],
  [45292, 'mmmmm', 'J'], [45323, 'mmmmm', 'F'], [45352, 'mmmmm', 'M'],
  [45383, 'mmmmm', 'A'], [45413, 'mmmmm', 'M'], [45444, 'mmmmm', 'J'],
  [45474, 'mmmmm', 'J'], [45505, 'mmmmm', 'A'], [45536, 'mmmmm', 'S'],
  [45566, 'mmmmm', 'O'], [45597, 'mmmmm', 'N'], [45627, 'mmmmm', 'D'],
  [45292, '[$-fr-FR]dddd', 'lundi'], [45293, '[$-fr-FR]dddd', 'mardi'],
  [45294, '[$-fr-FR]dddd', 'mercredi'], [45295, '[$-fr-FR]dddd', 'jeudi'],
  [45296, '[$-fr-FR]dddd', 'vendredi'], [45297, '[$-fr-FR]dddd', 'samedi'],
  [45298, '[$-fr-FR]dddd', 'dimanche'],
  [45292, 'mmmm', 'January'], [45292, 'dddd', 'Monday'], [45292, 'mmm', 'Jan'],
  [45292, '[$-de-DE]mmmm', 'Januar'], [45323, '[$-de-DE]mmmm', 'Februar'],
  [45352, '[$-de-DE]mmmm', 'März'], [45383, '[$-de-DE]mmmm', 'April'],
  [45292, '[$-fr-FR]mmmmm', 'j'], [45323, '[$-fr-FR]mmmmm', 'f'],
  [45352, '[$-fr-FR]mmmmm', 'm'], [45383, '[$-fr-FR]mmmmm', 'a'],
  [45413, '[$-fr-FR]mmmmm', 'm'], [45444, '[$-fr-FR]mmmmm', 'j'],
  [45474, '[$-fr-FR]mmmmm', 'j'], [45505, '[$-fr-FR]mmmmm', 'a'],
  [45536, '[$-fr-FR]mmmmm', 's'], [45566, '[$-fr-FR]mmmmm', 'o'],
  [45597, '[$-fr-FR]mmmmm', 'n'], [45627, '[$-fr-FR]mmmmm', 'd'],
] as const)('modern literal date %s under %s uses the compiled name locale', (serial, displayFormat, expected) => {
  const value = numberBackend.fromNumber(serial);
  expect(formatCellScalarValue(value, {displayFormat}, 'fr-FR', '', '', 'text')).toBe(expected);
  expect(formatCellDisplay({input: String(serial), value, format: {displayFormat}}, 'fr-FR')).toEqual({text: expected});
});
