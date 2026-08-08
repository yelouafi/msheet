import { describe, expect, it } from "vitest";
import { numberBackend } from "@msheet/core/numeric";
import {
  cellValueToClipboardText,
  cloneClipboard,
  parseTSV,
  stringifyTSV,
  type SpreadsheetClipboard,
} from "../clipboard";

describe("session clipboard helpers", () => {
  it("round-trips quoted TSV fields", () => {
    const rows = [
      ["plain", "with\ttab"],
      ["with\nline", "with \"quote\""],
    ];

    expect(parseTSV(stringifyTSV(rows))).toEqual(rows);
  });

  it("parses empty, escaped, multiline, and unquoted quote fields", () => {
    expect(parseTSV(
      "\"\"\t\"a\"\"b\"\r\nplain\"quote\"\t\"line\nvalue\"\n",
    )).toEqual([
      ["", "a\"b"],
      ["plain\"quote\"", "line\nvalue"],
    ]);
  });

  it("clones rich clipboard payload data", () => {
    const clipboard: SpreadsheetClipboard = {
      cells: {
        "0,0": {
          input: "A",
          format: { bold: true },
          valueText: "A",
        },
      },
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 0, col: 0 },
      },
      sourceSheetId: "sheet-1",
    };

    const cloned = cloneClipboard(clipboard);
    cloned.cells["0,0"]!.format!.bold = false;

    expect(clipboard.cells["0,0"]?.format?.bold).toBe(true);
  });

  it("serializes scalar values for plain-text clipboard data", () => {
    expect(cellValueToClipboardText(null)).toBe("");
    expect(cellValueToClipboardText("hello")).toBe("hello");
    expect(cellValueToClipboardText(true)).toBe("TRUE");
    expect(cellValueToClipboardText(numberBackend.fromNumber(12.5))).toBe("12.5");
  });
});
