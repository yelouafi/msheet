import { describe, expect, it } from "vitest";
import type { CellValue, NamedRange, Worksheet } from "@msheet/core/types";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { numberBackend } from "@msheet/core/numeric";
import { getAddressSheetPrefix, resolveNamedRangeFormulaResult } from "../../grid-runtime";
import { isReferenceValue } from "../../reference-value";

describe("grid runtime", () => {
  // Excel 16.114.1 loc17 generated probe, 2026-11-04 (including O'Brien escaping).
  it.each([
    ["1E+20", "'1E+20'!"],
    ["0.0000001", "'0.0000001'!"],
    ["2.5", "'2.5'!"],
    ["x", "x!"],
    ["a b", "'a b'!"],
    ["O'Brien", "'O''Brien'!"],
    ["Données", "Données!"],
    ["a.b", "a.b!"],
    ["_x", "_x!"],
    ["a-b", "'a-b'!"],
    ["A1", "'A1'!"],
    ["R1C1", "'R1C1'!"],
    ["2024", "'2024'!"],
  ])("quotes ADDRESS sheet name %s", (name, expected) => {
    expect(getAddressSheetPrefix(name)).toBe(expected);
  });

  describe("resolveNamedRangeFormulaResult", () => {
    const namedRange: NamedRange = {
      name: "Revenue",
      sheetId: "sheet1",
      start: { row: 1, col: 2 },
      end: { row: 2, col: 3 },
    };

    it("returns undefined for missing names", () => {
      expect(resolveNamedRangeFormulaResult(undefined, {}, () => [])).toBeUndefined();
    });

    it("returns #REF! when the named range sheet is missing", () => {
      const result = resolveNamedRangeFormulaResult(namedRange, {}, () => []);

      expect(result).toBeInstanceOf(SpreadsheetError);
      expect((result as SpreadsheetError).type).toBe(ErrorType.REF);
    });

    it("creates a formula reference value for existing named ranges", () => {
      const sheets = {
        sheet1: { name: "Sheet1" } as Worksheet,
      };
      const values: CellValue[][] = [
        [numberBackend.fromNumber(1), numberBackend.fromNumber(2)],
        [numberBackend.fromNumber(3), numberBackend.fromNumber(4)],
      ];
      const result = resolveNamedRangeFormulaResult(
        namedRange,
        sheets,
        (sheet, startRow, startCol, endRow, endCol) => {
          expect({ sheet, startRow, startCol, endRow, endCol }).toEqual({
            sheet: "Sheet1",
            startRow: 1,
            startCol: 2,
            endRow: 2,
            endCol: 3,
          });
          return values;
        },
      );

      expect(isReferenceValue(result)).toBe(true);
      if (!isReferenceValue(result)) throw new Error("Expected reference result");
      expect(result).toMatchObject({
        sheet: "Sheet1",
        startRow: 1,
        startCol: 2,
        height: 2,
        width: 2,
        values,
      });
    });
  });
});
