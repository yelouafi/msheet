import { describe, expect, it } from "vitest";
import type { CellValue, NamedRange, Worksheet } from "@msheet/core/types";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { numberBackend } from "@msheet/core/numeric";
import { resolveNamedRangeFormulaResult } from "../../grid-runtime";
import { isReferenceValue } from "../../reference-value";

describe("grid runtime", () => {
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
