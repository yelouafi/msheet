import { describe, expect, it } from "vitest";
import { readXlsx, writeXlsx, type XlsxWorkbook } from "../index";

describe("standalone XLSX archive API", () => {
  it("round-trips the format-native workbook model without an msheet document", async () => {
    const workbook: XlsxWorkbook = {
      dateSystem: "1900",
      calculationMode: "automatic",
      fullCalculationOnLoad: true,
      styles: [{}],
      sheets: [{
        name: "Sheet 1",
        visibility: "visible",
        showGridlines: true,
        frozenRows: 0,
        frozenColumns: 0,
        cells: [{ row: 0, col: 0, value: { kind: "string", value: "hello" } }],
        merges: [],
        columns: [],
        rows: [],
      }],
    };

    const bytes = await writeXlsx(workbook);
    const decoded = await readXlsx(bytes);

    expect(bytes.slice(0, 2)).toEqual(new Uint8Array([0x50, 0x4b]));
    expect(decoded.workbook.sheets[0]?.cells[0]?.value).toEqual({
      kind: "string",
      value: "hello",
    });
  });
});
