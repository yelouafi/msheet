import { describe, expect, it } from "vitest";
import type { CellFormat, Worksheet } from "../types";
import {
  CELL_HORIZONTAL_ALIGNS,
  MAX_CELL_FONT_SIZE,
  MIN_CELL_FONT_SIZE,
  cloneCellFormat,
  mergeCellFormats,
  normalizeCellFontSize,
  normalizeCellIndent,
  normalizeCellFormat,
  normalizeSheetCellFormats,
} from "../cell-format";

describe("cell format", () => {
  it("preserves centre-across in format operations without adding a menu choice", () => {
    expect(CELL_HORIZONTAL_ALIGNS).toEqual(["left", "center", "right"]);
    expect(normalizeCellFormat({align: "centerAcrossSelection"})).toEqual({align: "centerAcrossSelection"});
    expect(cloneCellFormat({align: "centerAcrossSelection"})).toEqual({align: "centerAcrossSelection"});
    expect(mergeCellFormats({align: "centerAcrossSelection"}, {bold: true})).toEqual({align: "centerAcrossSelection", bold: true});
    expect(mergeCellFormats({align: "centerAcrossSelection"}, {align: "center"})).toEqual({align: "center"});
  });

  it("normalizes font size bounds", () => {
    expect(normalizeCellFontSize(undefined)).toBeUndefined();
    expect(normalizeCellFontSize(Number.NaN)).toBeUndefined();
    expect(normalizeCellFontSize(4.2)).toBe(MIN_CELL_FONT_SIZE);
    expect(normalizeCellFontSize(80)).toBe(MAX_CELL_FONT_SIZE);
    expect(normalizeCellFontSize(12.6)).toBe(13);
  });

  it("normalizes indentation levels", () => {
    expect(normalizeCellIndent(undefined)).toBeUndefined();
    expect(normalizeCellIndent(Number.NaN)).toBeUndefined();
    expect(normalizeCellIndent(-2)).toBe(0);
    expect(normalizeCellIndent(2.6)).toBe(3);
    expect(normalizeCellIndent(99)).toBe(15);
    expect(normalizeCellFormat({ indent: 2.6 })).toEqual({ indent: 3 });
  });

  it("normalizes scalar fields and trims font labels while preserving format source", () => {
    expect(normalizeCellFormat({
      bold: true,
      fontFamily: "  Inter  ",
      fontSize: 14.4,
      displayFormat: "  0.00  ",
      displayFormatSource: "auto",
    })).toEqual({
      bold: true,
      fontFamily: "Inter",
      fontSize: 14,
      displayFormat: "  0.00  ",
      displayFormatSource: "auto",
    });
    expect(normalizeCellFormat({ fontFamily: " ", displayFormat: " " })).toBeUndefined();
  });

  it.each([" 0.00 ", "\t0.00\t", "0.00\\ ", "0.00_ ", "0.00* ",
    "#,##0.00_ ;[Red]\\-#,##0.00\\ "])("preserves nonempty number-format source %j through normalization, cloning and patches", displayFormat => {
    const format = {displayFormat, displayFormatSource: "auto" as const};
    expect(normalizeCellFormat(format)).toEqual(format);
    expect(cloneCellFormat(format)).toEqual(format);
    expect(mergeCellFormats(format, {bold: true})).toEqual({...format, bold: true});
    expect(mergeCellFormats({bold: true, displayFormat: "0%", displayFormatSource: "auto"}, {displayFormat}))
      .toEqual({bold: true, displayFormat});
  });

  it.each([undefined, "", " \t\r\n"])("clears blank number-format drafts %j and their source marker", displayFormat => {
    expect(normalizeCellFormat({displayFormat, displayFormatSource: "auto"})).toBeUndefined();
    expect(mergeCellFormats({bold: true, displayFormat: "0%", displayFormatSource: "auto"},
      {displayFormat, displayFormatSource: "auto"})).toEqual({bold: true});
  });

  it("normalizes data bars", () => {
    expect(normalizeCellFormat({
      dataBar: {
        color: " #3b82f6 ",
        axisColor: " #111827 ",
        ratio: 1.4,
        axisRatio: -0.2,
        direction: "negative",
        showValue: false,
      },
    })).toEqual({
      dataBar: {
        color: "#3b82f6",
        axisColor: "#111827",
        ratio: 1,
        axisRatio: 0,
        direction: "negative",
        showValue: false,
      },
    });
    expect(normalizeCellFormat({ dataBar: { color: "red" } as never })).toBeUndefined();
  });

  it("clones and merges cell formats", () => {
    expect(cloneCellFormat({ fontSize: 13.2 })).toEqual({ fontSize: 13 });
    expect(mergeCellFormats(
      { bold: true, displayFormat: "0.00", displayFormatSource: "auto" },
      { italic: true, displayFormat: undefined },
    )).toEqual({
      bold: true,
      italic: true,
    });
    expect(mergeCellFormats(
      { displayFormat: "0.00", displayFormatSource: "auto" },
      { displayFormat: "0%" },
    )).toEqual({ displayFormat: "0%" });
  });

  it("clones every declared format field through the runtime normalizers", () => {
    const format: Required<CellFormat> = {
      bold: true,
      italic: false,
      underline: true,
      strikethrough: false,
      fontFamily: "Inter",
      fontSize: 14,
      textColor: "#112233",
      bgColor: "#ddeeff",
      align: "center",
      verticalAlign: "middle",
      wrapStyle: "wrap",
      indent: 2,
      displayFormat: "0.00",
      displayFormatSource: "auto",
      locked: false,
      hiddenFormula: true,
      dataBar: {
        color: "#336699",
        ratio: 0.75,
        axisRatio: 0.25,
        axisColor: "#000000",
        direction: "positive",
        showValue: false,
      },
      iconSet: { iconSet: "3Arrows", iconIndex: 2, showValue: false },
    };

    const clone = cloneCellFormat(format);
    expect(clone).toEqual(format);
    expect(clone).not.toBe(format);
    expect(clone?.dataBar).not.toBe(format.dataBar);
    expect(clone?.iconSet).not.toBe(format.iconSet);
  });

  it("normalizes every sheet cell format in place", () => {
    const sheet = {
      id: "sheet1",
      name: "Sheet1",
      cells: {
        "0,0": { input: "", value: null, format: { fontSize: 3 } },
        "0,1": { input: "", value: null, format: { fontFamily: " " } },
      },
      borderEdges: {},
      merges: {},
      columnWidths: {},
      rowHeights: {},
    } satisfies Worksheet;

    normalizeSheetCellFormats(sheet);

    expect(sheet.cells["0,0"].format).toEqual({ fontSize: MIN_CELL_FONT_SIZE });
    expect(sheet.cells["0,1"].format).toBeUndefined();
  });
});
