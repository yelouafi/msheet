import { describe, expect, it } from "vitest";

import {
  buildDateSerial,
  formatTemporalInput,
  parseTemporalInput,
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
