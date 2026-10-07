import { expect, it } from "vitest";
import { ClipboardTextLimitError, parseTSV, stringifyTSV } from "../clipboard-text";

it("round-trips quoted tabs, line breaks, quotes and empty columns from immutable rows", () => {
  const rows = Object.freeze([
    Object.freeze(["a\tb", "line\r\nbreak", 'say "yes"', ""]),
    Object.freeze(["", "尾", "=A1", "last"]),
  ]);
  const encoded = stringifyTSV(rows);
  expect(parseTSV(encoded)).toEqual(rows);
  expect(encoded).toContain('"say ""yes"""');
});

it("accepts host line endings while preserving quoted line endings", () => {
  expect(parseTSV('a\tb\r\n"x\r\ny"\tz\r\n')).toEqual([["a", "b"], ["x\r\ny", "z"]]);
  expect(parseTSV("")).toEqual([]);
});

it("preserves a single blank cell and trailing blank rows", () => {
  for (const rows of [[[""]], [["value"], [""]], [[""], [""], [""]]]) {
    expect(parseTSV(stringifyTSV(rows))).toEqual(rows);
  }
  expect(stringifyTSV([])).toBe("");
});

it("bounds parsed fields without counting an ignored final host newline", () => {
  expect(parseTSV("a\tb\r\n", 2)).toEqual([["a", "b"]]);
  expect(() => parseTSV("a\tb\tc", 2)).toThrow(ClipboardTextLimitError);
});

it("scans long quoted segments while preserving embedded delimiters and incomplete final quotes", () => {
  const long = 'publication metadata '.repeat(1000);
  const rows = [[`${long}\t\r\n"quote"${long}`, "", "tail"]];
  expect(parseTSV(stringifyTSV(rows), 3)).toEqual(rows);
  expect(() => parseTSV(stringifyTSV(rows), 2)).toThrow(ClipboardTextLimitError);
  expect(parseTSV(`"${long}\tunterminated`)).toEqual([[`${long}\tunterminated`]]);
  expect(parseTSV('"escaped""unterminated')).toEqual([['escaped"unterminated']]);
});
