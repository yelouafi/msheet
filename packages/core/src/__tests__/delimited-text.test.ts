import { describe, expect, it } from "vitest";
import {
  DelimitedTextParseError,
  parseDelimitedText,
  serializeDelimitedText,
} from "../delimited-text";

describe("delimited text import/export helpers", () => {
  it.each(["," as const, "\t" as const])("preserves quoted file field line endings without changing clipboard normalization (%s)", delimiter => {
    const source = 'ID' + delimiter + 'Note\r\n00123' + delimiter + '"one\r\ntwo\rthree\nfour"';
    const rows = parseDelimitedText(source, {delimiter, preserveFieldLineEndings: true});
    expect(rows).toEqual([["ID", "Note"], ["00123", "one\r\ntwo\rthree\nfour"]]);
    const exported = serializeDelimitedText(rows, {delimiter, preserveFieldLineEndings: true});
    expect(exported).toBe('ID' + delimiter + 'Note\n00123' + delimiter + '"one\r\ntwo\rthree\nfour"');
    expect(parseDelimitedText(source, {delimiter})).toEqual([["ID", "Note"], ["00123", "one\ntwo\nthree\nfour"]]);
    expect(serializeDelimitedText([["one\rtwo"]], {delimiter, preserveFieldLineEndings: true})).toBe('"one\rtwo"');
  });
  it("parses CSV quoted fields, escaped quotes, delimiters, and embedded newlines", () => {
    expect(parseDelimitedText(
      "\"Name\",\"Note\"\r\n\"Ada\",\"hello, \"\"world\"\"\"\r\n\"Linus\",\"line 1\r\nline 2\"",
      { delimiter: "," },
    )).toEqual([
      ["Name", "Note"],
      ["Ada", "hello, \"world\""],
      ["Linus", "line 1\nline 2"],
    ]);
  });

  it("parses TSV with quoted fields when present", () => {
    expect(parseDelimitedText(
      "Name\tNote\n\"Ada\"\t\"hello\tthere\"",
      { delimiter: "\t" },
    )).toEqual([
      ["Name", "Note"],
      ["Ada", "hello\tthere"],
    ]);
  });

  it("keeps trailing empty cells and intentional trailing empty rows", () => {
    expect(parseDelimitedText("a,b,\r\nc,,\r\n", { delimiter: "," })).toEqual([
      ["a", "b", ""],
      ["c", "", ""],
    ]);
    expect(parseDelimitedText("a\n\n", { delimiter: "," })).toEqual([
      ["a"],
      [""],
    ]);
  });

  it("handles empty files without producing a phantom row", () => {
    expect(parseDelimitedText("", { delimiter: "," })).toEqual([]);
  });

  it("reports unterminated quoted fields", () => {
    expect(() => parseDelimitedText("\"a,b", { delimiter: "," }))
      .toThrow(DelimitedTextParseError);
  });

  it("bounds empty fields and records while accepting the exact field limit", () => {
    for (const delimiter of [",", "\t"] as const) {
      const text = `${delimiter}\r\n${delimiter}`;
      expect(parseDelimitedText(text, {delimiter, maxFields: 4})).toEqual([["", ""], ["", ""]]);
      expect(() => parseDelimitedText(text, {delimiter, maxFields: 3}))
        .toThrow(expect.objectContaining({code: "fieldLimit", offset: text.length}));
      expect(() => parseDelimitedText(`${delimiter}${delimiter}\"unterminated`, {delimiter, maxFields: 1}))
        .toThrow(expect.objectContaining({code: "fieldLimit", offset: 1}));
    }
    expect(parseDelimitedText("", {delimiter: ",", maxFields: 0})).toEqual([]);
    expect(() => parseDelimitedText("\n", {delimiter: ",", maxFields: 0}))
      .toThrow(expect.objectContaining({code: "fieldLimit"}));
    expect(parseDelimitedText("\"a,b\nc\"", {delimiter: ",", maxFields: 1})).toEqual([["a,b\nc"]]);
  });

  it("checks text length before parsing and rejects invalid limit configuration", () => {
    expect(parseDelimitedText("a,b", {delimiter: ",", maxLength: 3})).toEqual([["a", "b"]]);
    expect(() => parseDelimitedText("\"abc", {delimiter: ",", maxLength: 3}))
      .toThrow(expect.objectContaining({code: "textLimit", offset: 3}));
    for (const limit of [-1, 0.5, Infinity, NaN, Number.MAX_SAFE_INTEGER + 1]) {
      expect(() => parseDelimitedText("", {delimiter: ",", maxLength: limit})).toThrow(TypeError);
      expect(() => parseDelimitedText("", {delimiter: ",", maxFields: limit})).toThrow(TypeError);
    }
  });

  it("serializes CSV with deterministic line endings and escaping", () => {
    expect(serializeDelimitedText([
      ["Name", "Note"],
      ["Ada", "hello, \"world\""],
      ["Linus", "line 1\r\nline 2"],
      ["", ""],
    ], { delimiter: "," })).toBe(
      "Name,Note\nAda,\"hello, \"\"world\"\"\"\nLinus,\"line 1\nline 2\"\n,",
    );
  });

  it("serializes TSV and quotes tab/newline content", () => {
    expect(serializeDelimitedText([
      ["Name", "Note"],
      ["Ada", "hello\tthere"],
      ["single"],
      [""],
    ], { delimiter: "\t" })).toBe(
      "Name\tNote\nAda\t\"hello\tthere\"\nsingle\n\"\"",
    );
  });
});
