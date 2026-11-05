import {afterEach, expect, it, vi} from "vitest";
import {captureEvaluationClock, localDateTimeParts, localDateTimeSerial} from "../temporal";

afterEach(() => vi.unstubAllEnvs());
it.each([
  ["2026-12-31T23:30:00Z", -720, 46387.479166666664, 2026, 12, 31, 11, 30],
  ["2026-12-31T23:30:00Z", 0, 46387.979166666664, 2026, 12, 31, 23, 30],
  ["2026-12-31T23:30:00Z", 345, 46388.21875, 2027, 1, 1, 5, 15],
  ["2026-12-31T23:30:00Z", 840, 46388.5625, 2027, 1, 1, 13, 30],
  ["2027-01-01T00:30:00Z", -720, 46387.520833333336, 2026, 12, 31, 12, 30],
  ["2027-01-01T00:30:00Z", 0, 46388.020833333336, 2027, 1, 1, 0, 30],
  ["2027-01-01T00:30:00Z", 345, 46388.260416666664, 2027, 1, 1, 6, 15],
  ["2027-01-01T00:30:00Z", 840, 46388.604166666664, 2027, 1, 1, 14, 30],
] as const)("clock calendar at %s with offset %i", (time, timeZoneOffsetMinutes, serial, year, month, day, hours, minutes) => {
  vi.stubEnv("TZ", "America/Los_Angeles");
  const clock = {time: Date.parse(time), timeZoneOffsetMinutes};
  expect(localDateTimeSerial(clock)).toBe(serial);
  expect(localDateTimeParts(clock)).toEqual({year, month, day, hours, minutes, seconds: 0, ms: 0});
});
it("uses the capture-time offset at a DST transition and retains parts below whole seconds", () => {
  vi.stubEnv("TZ", "Europe/Paris");
  const clock = {time: Date.parse("2026-03-29T00:30:12.345Z"), timeZoneOffsetMinutes: 60};
  expect(localDateTimeParts(clock)).toEqual({year: 2026, month: 3, day: 29, hours: 1, minutes: 30, seconds: 12, ms: 345});
  expect(localDateTimeSerial(clock)).toBeCloseTo(46110.06263888889, 10);
  expect(localDateTimeSerial({time: Date.parse("2026-03-29T00:30:00Z"), timeZoneOffsetMinutes: 60})).toBe(46110.0625);
});
it("captures east-positive offsets and positive zero in UTC", () => {
  vi.stubEnv("TZ", "UTC");
  const clock = captureEvaluationClock(new Date("2027-01-01T00:30:00Z"));
  expect(clock).toEqual({time: 1798763400000, timeZoneOffsetMinutes: 0});
  expect(Object.is(clock.timeZoneOffsetMinutes, -0)).toBe(false);
  vi.stubEnv("TZ", "America/Los_Angeles");
  expect(captureEvaluationClock(new Date("2027-01-01T00:30:00Z"))).toEqual({time: 1798763400000, timeZoneOffsetMinutes: -480});
  vi.stubEnv("TZ", "Europe/Paris");
  expect(captureEvaluationClock(new Date("2026-07-01T00:30:00Z"))).toEqual({time: 1782865800000, timeZoneOffsetMinutes: 120});
});
