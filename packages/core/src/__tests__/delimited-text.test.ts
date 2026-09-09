import { describe, expect, it } from "vitest";
import {
  DelimitedTextParseError,
  parseDelimitedText,
  serializeDelimitedText,
} from "../delimited-text";

describe("delimited text import/export helpers", () => {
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
