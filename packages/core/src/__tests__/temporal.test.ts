import { describe, expect, it } from "vitest";

import {
  buildDateSerial,
  formatTemporalInput,
  parseTemporalInput,
  reconstructStoredTemporalInput,
} from "../temporal";

describe("parseTemporalInput", () => {
  it("parses the supported date, time, and date-time shapes", () => {
    expect(parseTemporalInput("2026-08-07", "en-US")).toMatchObject({ kind: "date" });
    expect(parseTemporalInput("8/7/2026", "en-US")).toMatchObject({ kind: "date" });
    expect(parseTemporalInput("22-MAY-2011", "en-US")).toMatchObject({ kind: "date" });
    expect(parseTemporalInput("13:45:10", "en-US")).toMatchObject({ kind: "time" });
    expect(parseTemporalInput("2026-08-07 13:45", "en-US")).toMatchObject({
      kind: "date-time",
    });
  });

  it("rejects ordinary prose and long date-like text", () => {
    expect(parseTemporalInput("Article 12", "en-US")).toBeNull();
    expect(parseTemporalInput("Published in bulletin 12.34", "en-US")).toBeNull();
    expect(parseTemporalInput(`2026-08-07 ${"notes ".repeat(20)}`, "en-US")).toBeNull();
  });

  it("reparses localized dates whose separators contain bidi controls", () => {
    const serialNumber = buildDateSerial(2026, 8, 1);
    const formatted = formatTemporalInput(serialNumber, "date", "ar-EG", "dmy");
    expect(parseTemporalInput(formatted, "ar-EG", "dmy")).toEqual({
      kind: "date",
      shape: {kind: "date-numeric"},
      serialNumber,
    });
  });
});

it.each([
  ['1/2/2024', {kind: 'date-numeric'}, 'date', 45293],
  ['Jan-2-2024', {kind: 'date-month-name'}, 'date', 45293],
  ['Jan 2 2024', {kind: 'date-month-name'}, 'date', 45293],
  ['2-Jan-24', {kind: 'date-month-name'}, 'date', 45293],
  ['13:30', {kind: 'time', seconds: false, ampm: false}, 'time', 0.5625],
  ['13:30:00', {kind: 'time', seconds: true, ampm: false}, 'time', 0.5625],
  ['1:30 pm', {kind: 'time', seconds: false, ampm: true}, 'time', 0.5625],
  ['1:30:00 PM', {kind: 'time', seconds: true, ampm: true}, 'time', 0.5625],
  ['2024-01-02T13:30', {kind: 'date-time'}, 'date-time', 45293.5625],
] as const)('reports entry shape without changing the serial for %s', (input, shape, kind, serialNumber) => {
  expect(parseTemporalInput(input, 'en-US')).toEqual({kind, serialNumber, shape});
});


it.each([
  ['1:5', 3900/86400, {kind: 'time', seconds: false, ampm: false}],
  ['1:5:7', 3907/86400, {kind: 'time', seconds: true, ampm: false}],
  ['12:5 PM', 43500/86400, {kind: 'time', seconds: false, ampm: true}],
  ['0:0', 0, {kind: 'time', seconds: false, ampm: false}],
  ['5:00.', 5/24, {kind: 'time', seconds: false, ampm: false}],
  ['24:00', 1, {kind: 'time', seconds: false, ampm: false, duration: true}],
  ['30:0', 1.25, {kind: 'time', seconds: false, ampm: false, duration: true}],
  ['30:5:5', 108305/86400, {kind: 'time', seconds: true, ampm: false, duration: true}],
  ['100:5', 360300/86400, {kind: 'time', seconds: false, ampm: false, duration: true}],
  ['100:00:00', 100/24, {kind: 'time', seconds: true, ampm: false, duration: true}],
  ['9999:59:59', 35999999/86400, {kind: 'time', seconds: true, ampm: false, duration: true}],
  ['1:75', 0.09375, {kind: 'general'}],
  ['0:75', 4500/86400, {kind: 'general'}],
  ['0:60', 1/24, {kind: 'general'}],
  ['1:100', 9600/86400, {kind: 'general'}],
  ['1:30:75', 5475/86400, {kind: 'general'}],
  ['1:30:100', 5500/86400, {kind: 'general'}],
  ['0:59:60', 1/24, {kind: 'general'}],
  ['23:59:60', 1, {kind: 'general'}],
  ['12:30.5', 750.5/86400, {kind: 'time', seconds: true, ampm: false, fraction: true}],
  ['12:75.5', 795.5/86400, {kind: 'time', seconds: true, ampm: false, fraction: true}],
  ['90:00.5', 5400.5/86400, {kind: 'time', seconds: true, ampm: false, fraction: true}],
  ['1:2:3.5', 3723.5/86400, {kind: 'time', seconds: true, ampm: false, fraction: true}],
  ['30:00:00.5', 108000.5/86400, {kind: 'time', seconds: true, ampm: false, duration: true, fraction: true}],
  ['12:30.12345', 750.123/86400, {kind: 'time', seconds: true, ampm: false, fraction: true}],
  ['12:30.5 PM', 0.5 + 750.5/86400, {kind: 'time', seconds: true, ampm: true, fraction: true}],
  ['1:30:00.5 PM', 48600.5/86400, {kind: 'time', seconds: true, ampm: true, fraction: true}],
] as const)('DUR-b entry oracle %s', (input, serialNumber, shape) => {
  expect(parseTemporalInput(input, 'en-US')).toEqual({kind: 'time', serialNumber, shape});
});

it.each(['-1:30', '30:00 PM', '30:00 AM', '1:75 PM', '30:75', '24:60', '9999:60',
  '9998:120', '99:99', '10000:00', '9999:59:60', '030:00', '0030:00', '1:1000', '1:30:1000', '1:30:75 PM', '24:60:00.5', '-0:12:30.5'])
('DUR-b rejects invalid entry %s', input => expect(parseTemporalInput(input, 'en-US')).toBeNull());

it('DUR-b date suffixes and workbook decimal separator', () => {
  expect(parseTemporalInput('1/2/2024 30:00', 'en-US')).toEqual({kind: 'date-time', serialNumber: 45294.25, shape: {kind: 'general'}});
  expect(parseTemporalInput('1/2/2024 12:30:15.5', 'en-US')).toEqual({kind: 'date-time', serialNumber: 45293 + 45015.5/86400,
    shape: {kind: 'time', seconds: true, ampm: false, fraction: true}});
  expect(parseTemporalInput('12:30,5', 'fr-FR')?.serialNumber).toBe(750.5/86400);
  expect(parseTemporalInput('12:30.5', 'fr-FR')).toBeNull();
  expect(parseTemporalInput('12:30,5', 'en-US')).toBeNull();
  expect(parseTemporalInput('12:30,5', 'en-US', 'mdy', {grammar: 'input', decimalSeparator: ','})?.serialNumber).toBe(750.5/86400);
  expect(parseTemporalInput('12:30.5', 'fr-FR', 'dmy', {grammar: 'input', decimalSeparator: '.'})?.serialNumber).toBe(750.5/86400);
});


it.each([
  ['12:30.1236', 750.124],
  ['12:30.9996', 751],
  ['12:30.1234', 750.123],
  ['12:59.9999', 780],
  ['12:30.1235', 750.124],
] as const)('DUR-b rounds entry fractions half up for %s in both locales', (input, seconds) => {
  for (const locale of ['en-US', 'fr-FR']) {
    expect(parseTemporalInput(input.replace('.', locale === 'fr-FR' ? ',' : '.'), locale)).toEqual({
      kind: 'time', serialNumber: seconds/86400,
      shape: {kind: 'time', seconds: true, ampm: false, fraction: true},
    });
  }
});

it('DUR-b reconstructs a rounded day boundary as elapsed time', () => {
  const stored = reconstructStoredTemporalInput(0.99999999999, 'time', 'en-US');
  expect(stored).toEqual({input: '24:00:00', serialNumber: 1});
  expect(parseTemporalInput(stored.input, 'en-US')).toEqual({kind: 'time', serialNumber: 1,
    shape: {kind: 'time', seconds: true, ampm: false, duration: true}});
});
