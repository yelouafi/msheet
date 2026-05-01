import { describe, expect, it } from "vitest";
import { getCellBorderStyle } from "@msheet/core/borders";
import type { CellFormat, Worksheet } from "@msheet/core/types";
import { migrateLegacyBorders } from "../formatting";

describe("legacy border migration", () => {
  it("moves legacy cell border fields into sheet border edges using merge bounds", () => {
    const sheet: Worksheet = {
      id: "sheet-1",
      name: "Sheet1",
      cells: {
        "0,0": {
          input: "Merged",
          value: "Merged",
          format: {
            bold: true,
            borderBottom: true,
            borderColor: "#ff0000",
            borderWidth: 2,
          } as CellFormat,
        },
      },
      borderEdges: {},
      merges: {
        "0,0": {
          start: { row: 0, col: 0 },
          end: { row: 0, col: 1 },
        },
      },
      columnWidths: {},
      rowHeights: {},
    };

    migrateLegacyBorders(sheet);

    expect(getCellBorderStyle(sheet.borderEdges, 0, 0, "bottom")).toEqual({
      color: "#ff0000",
      width: 2,
      lineStyle: "solid",
    });
    expect(getCellBorderStyle(sheet.borderEdges, 0, 1, "bottom")).toEqual({
      color: "#ff0000",
      width: 2,
      lineStyle: "solid",
    });
    expect(sheet.cells["0,0"]?.format).toEqual({ bold: true });
  });
});
