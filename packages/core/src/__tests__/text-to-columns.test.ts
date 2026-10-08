import {describe, expect, it} from "vitest";
import {parseTextToColumnsRow, SpreadsheetTextToColumnsParseError, TextToColumnsLimitError} from "../text-to-columns";

describe("Text to Columns parsing", () => {
  it("treats embedded record breaks as cell text and supports a Unicode delimiter", () => {
    expect(parseTextToColumnsRow('a\nline🍵"b🍵c"🍵', {delimiter: "🍵", quote: "double"}))
      .toEqual(["a\nline", "b🍵c", ""]);
    expect(() => parseTextToColumnsRow("a", {delimiter: "\"", quote: "double"}))
      .toThrow(expect.objectContaining({code: "delimiterMatchesQuote"}));
  });

  it("bounds output before retaining an oversized row, counting empty fields", () => {
    expect(parseTextToColumnsRow(",,", {delimiter: ",", quote: "double", maxFields: 3})).toEqual(["", "", ""]);
    expect(() => parseTextToColumnsRow(",,", {delimiter: ",", quote: "double", maxFields: 2}))
      .toThrow(expect.objectContaining({limit: "fields", offset: 2}));
    expect(() => parseTextToColumnsRow(',,"unterminated', {delimiter: ",", quote: "double", maxFields: 1}))
      .toThrow(TextToColumnsLimitError);
    expect(parseTextToColumnsRow('"a,b"', {delimiter: ",", quote: "double", maxFields: 1})).toEqual(["a,b"]);
    expect(() => parseTextToColumnsRow("", {delimiter: ",", quote: "none", maxFields: 0}))
      .toThrow(TextToColumnsLimitError);
  });

  it("bounds input before parsing and rejects invalid limit configuration", () => {
    expect(parseTextToColumnsRow("a,b", {delimiter: ",", quote: "none", maxLength: 3})).toEqual(["a", "b"]);
    expect(() => parseTextToColumnsRow('"abc', {delimiter: ",", quote: "double", maxLength: 3}))
      .toThrow(expect.objectContaining({limit: "length", offset: 3}));
    for (const value of [-1, 1.5, Infinity, NaN, Number.MAX_SAFE_INTEGER + 1]) {
      expect(() => parseTextToColumnsRow("", {delimiter: ",", quote: "none", maxFields: value})).toThrow(TypeError);
      expect(() => parseTextToColumnsRow("", {delimiter: ",", quote: "none", maxLength: value})).toThrow(TypeError);
    }
  });
  it("handles consecutive delimiters, double-quoted fields, and escaped quotes", () => {
    expect(parseTextToColumnsRow('Tea,,"Rabat, Morocco","a""b"', {
      delimiter: ",",
      quote: "double",
    })).toEqual(["Tea", "", "Rabat, Morocco", 'a"b']);
  });

  it("supports a custom delimiter and single or disabled quote handling", () => {
    expect(parseTextToColumnsRow("Tea|'Rabat|Morocco'|12", {
      delimiter: "|",
      quote: "single",
    })).toEqual(["Tea", "Rabat|Morocco", "12"]);
    expect(parseTextToColumnsRow('"a,b",c', {
      delimiter: ",",
      quote: "none",
    })).toEqual(['"a', 'b"', "c"]);
  });

  it("rejects invalid delimiters and unterminated quoted fields", () => {
    expect(() => parseTextToColumnsRow("a,b", {
      delimiter: "",
      quote: "double",
    })).toThrow(SpreadsheetTextToColumnsParseError);
    expect(() => parseTextToColumnsRow('"a,b', {
      delimiter: ",",
      quote: "double",
    })).toThrow(expect.objectContaining({ code: "unterminatedQuote" }));
  });
});
