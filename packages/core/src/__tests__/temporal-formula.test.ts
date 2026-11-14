import {captureEvaluationClock} from "@msheet/core/temporal";
import {expect, it, vi} from "vitest";
import {parseTemporalInput} from "../temporal";
const options = {grammar: "formula" as const, clock: captureEvaluationClock(new Date("2026-11-05T12:00:00Z")), decimalSeparator: ","};
const parse = (text: string) => parseTemporalInput(text, "fr-FR", "dmy", options);
// Excel 16.114.1 loc19/22/23/24/25: literal date serial oracles.
it.each([
  ["1/2", 46054], ["1-2", 46054], ["31/12", 46387], ["2-Feb", 46055],
  ["2/2022", 44593], ["2-2022", 44593], ["2/22", 44593], ["2/30", 10990], ["2/99", 36192],
  ["Dec-2022", 44896], ["Feb-2", 37288], ["Feb 2", 37288], ["Feb-30", 10990],
  ["1/2/29", 47150], ["1/2/30", 10990], ["1/2/3", 37653],
  ["12/13", 41609], ["1/13", 41275], ["2-2", 46055],
  ["Feb-0", 36557], ["Feb-00", 36557], ["1/2/0", 36557], ["1/2/00", 36557],
  ["1 Feb 2022", 44593], ["31-Dec-2022", 44926], ["2022/12/31", 44926], ["2022-12-31", 44926],
] as const)("formula date grammar loc25 %s", (text, serialNumber) => {
  expect(parse(text)).toEqual({kind: "date", serialNumber});
});
it.each(["13/13", "1/00", "13/2022", "2022-12", "1/2/123", "31.12.2022", "1.5.2022",
  "February 1, 2022", "31 déc. 2022", "12-31-2022", "29/2", "31/4", "0/2", "32/1", "Feb-123", "2/0000",
  "25:00 PM", "12:30:15.5"])("formula grammar rejects loc25 %s", text => expect(parse(text)).toBeNull());
it.each([
  ["1/2 14:30", 46054 + 14.5/24, "date-time"],
  ["25:00", 25/24, "time"], ["12:30:15,5", 45015.5/86400, "time"],
  ["24:00", 1, "time"], ["23:60", 1, "time"], ["100:00", 100/24, "time"],
  ["30:15,5", 1815.5/86400, "time"], ["1/2 25:00", 46055 + 1/24, "date-time"],
  ["Feb 2 14:30", 37288 + 14.5/24, "date-time"], ["1 Feb 2022 14:30", 44593 + 14.5/24, "date-time"],
  ["31/12/2022 2:30 PM", 44926 + 14.5/24, "date-time"],
] as const)("formula time grammar loc25 %s", (text, serial, kind) => {
  const result = parse(text);
  expect(result?.kind).toBe(kind);
  expect(result?.serialNumber).toBeCloseTo(serial, 10);
});
it("formula date-time consumes the full space separator loc27", () => {
  const result = parse("31/12/2022  14:30");
  expect(result?.kind).toBe("date-time");
  expect(result?.serialNumber).toBeCloseTo(44926.604166666664, 10);
});
it.each(["31/12/2022 T14:30", "31/12/2022T14:30"])("formula date-time rejects T separator loc27 %s", text => {
  expect(parse(text)).toBeNull();
});
it("formula date-time accepts a 32k space separator without a length cap", () => {
  const result = parse(`31/12/2022${" ".repeat(32_000)}14:30`);
  expect(result?.kind).toBe("date-time");
  expect(result?.serialNumber).toBeCloseTo(44926.604166666664, 10);
});
it.each(["31/12/2022  14:30", "31/12/2022 T14:30", "31/12/2022T14:30"])(
  "input date-time keeps its existing space and T separators %s", text => {
    expect(parseTemporalInput(text, "fr-FR", "dmy")).toEqual({kind: "date-time", shape: {kind: "date-time"}, serialNumber: 44926.604166666664});
    expect(parseTemporalInput(text, "fr-FR", "dmy", {grammar: "input"}))
      .toEqual({kind: "date-time", shape: {kind: "date-time"}, serialNumber: 44926.604166666664});
  });
it("requires captured now in formula options at the type boundary", () => {
  const requiresNow = () => {
    // @ts-expect-error Formula grammar may never default to the wall clock.
    parseTemporalInput("1/2", "fr-FR", "dmy", {grammar: "formula", decimalSeparator: ","});
  };
  expect(requiresNow).toBeTypeOf("function");
});
it.each([
  ["2027-01-01T00:30:00Z", 46054], ["2027-01-01T08:30:00Z", 46419],
] as const)("partial dates use the local captured year near New Year %s", (time, serialNumber) => {
  vi.stubEnv("TZ", "America/Los_Angeles");
  try {
    const now = new Date(time);
    expect(parseTemporalInput("1/2", "fr-FR", "dmy", {...options, clock: captureEvaluationClock(now)})).toEqual({kind: "date", serialNumber});
  } finally {vi.unstubAllEnvs();}
});
it.each([
  ["31.12.2022", {kind: "date", shape: {kind: "date-numeric"}, serialNumber: 44926}], ["1/2", null], ["2/2022", null], ["25:00", {kind: "time", shape: {kind: "time", seconds: false, ampm: false, duration: true}, serialNumber: 25/24}], ["Feb-2", null],
] as const)("default and explicit input grammar agree for %s", (text, expected) => {
  expect(parseTemporalInput(text, "fr-FR", "dmy")).toEqual(expected);
  expect(parseTemporalInput(text, "fr-FR", "dmy", {grammar: "input"})).toEqual(expected);
});
it.each([
  ["2/1", 46054], ["2-1", 46054], ["12/31", 46387], ["2/2022", 44593], ["2/22", 46075],
  ["2/1/3", 37653], ["2/1/29", 47150], ["2/1/30", 10990],
] as const)("en-US m/d mirror inferred, unprobed %s", (text, serialNumber) => {
  expect(parseTemporalInput(text, "en-US", "mdy", options)).toEqual({kind: "date", serialNumber});
});
it("locale-specific dot separator and ymd two-part order are inferred, unprobed", () => {
  expect(parseTemporalInput("31.12.2022", "de-DE", "dmy", options)).toEqual({kind: "date", serialNumber: 44926});
  expect(parseTemporalInput("2/1", "ja-JP", "ymd", options)).toEqual({kind: "date", serialNumber: 46054});
});
it("dot fractional seconds with dot decimal are inferred, unprobed", () => {
  expect(parseTemporalInput("12:30:15.5", "en-US", "mdy", {...options, decimalSeparator: "."})?.serialNumber)
    .toBeCloseTo(45015.5/86400, 10);
  expect(parseTemporalInput("12:30:15,5", "en-US", "mdy", {...options, decimalSeparator: "."})).toBeNull();
});

it.each(["13:30 PM", "24:00 AM"])("formula AM/PM hour bounds loc26 reject %s", text => {
  expect(parse(text)).toBeNull();
});
it.each([["12:00 AM", 0], ["12:00 PM", 0.5]] as const)("formula AM/PM boundary loc26 %s", (text, serialNumber) => {
  expect(parse(text)).toEqual({kind: "time", serialNumber});
});

it.each(["x", "x:00"])("rejects 32k whitespace-padded formula text within a linear baseline budget: %s", suffix => {
  const text = `1${" ".repeat(32_000)}${suffix}`;
  // Use the fastest of three runs to tolerate scheduler pauses. The linear
  // normalization baseline scales the budget on slow hosts; 100ms leaves ample
  // headroom over the normal sub-ms parse but catches the old ~560ms backtrack.
  let baselineMs = Infinity;
  let parseMs = Infinity;
  for (let attempt = 0; attempt < 3; attempt++) {
    const baselineStart = performance.now();
    expect(text.replace(/ /g, "").trim()).toBe(`1${suffix}`);
    baselineMs = Math.min(baselineMs, performance.now() - baselineStart);
    const parseStart = performance.now();
    expect(parse(text)).toBeNull();
    parseMs = Math.min(parseMs, performance.now() - parseStart);
  }
  expect(parseMs).toBeLessThan(Math.max(100, baselineMs * 50));
});

it.each(["\n", "\r", "\u2028", "\u2029"])("formula date-time split preserves existing single-line grammar: %j", separator => {
  expect(parse(`1/2 12:30${separator}PM`)).toBeNull();
});

it("two-part calendar dates precede month/year (rule-derived, unprobed padded month)", () => {
  expect(parse("1/02")).toEqual({kind: "date", serialNumber: 46054});
});
it("formula time field limits carry sixty and reject larger fields (rule-derived, unprobed seconds)", () => {
  expect(parse("12:30:60")?.serialNumber).toBeCloseTo(45060/86400, 10);
  expect(parse("12:61")).toBeNull();
  expect(parse("12:30:61")).toBeNull();
});

it("formula duration hours have no digit-count limit (rule-derived, unprobed long duration)", () => {
  const duration = "10000000000000000000000000000000000000000000000000000000000000000:00";
  const result = parse(duration);
  expect(result?.kind).toBe("time");
  expect(result?.serialNumber).toBe(4.1666666666666666e62);
  expect(parse(`1/2 ${duration}`)).toEqual({kind: "date-time", serialNumber: 4.1666666666666666e62});
});
