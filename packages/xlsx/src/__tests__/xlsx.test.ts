import { describe, expect, it } from "vitest";
import {
  createOoxmlPackage,
  readOoxmlArchive,
  writeOoxmlArchive,
} from "@msheet/ooxml";
import {
  encodeXlsxCoreWorkbook,
  readXlsx,
  writeXlsx,
  type XlsxWorkbook,
} from "../index";

function workbookWithCell(
  value?: XlsxWorkbook["sheets"][number]["cells"][number]["value"],
): XlsxWorkbook {
  return {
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
      cells: value ? [{ row: 0, col: 0, value }] : [],
      merges: [],
      columns: [],
      rows: [],
    }],
  };
}

describe("standalone XLSX archive API", () => {
  it("round-trips the format-native workbook model without an msheet document", async () => {
    const workbook = workbookWithCell({ kind: "string", value: "hello" });

    const bytes = await writeXlsx(workbook);
    const decoded = await readXlsx(bytes);

    expect(bytes.slice(0, 2)).toEqual(new Uint8Array([0x50, 0x4b]));
    expect(decoded.workbook.sheets[0]?.cells[0]?.value).toEqual({
      kind: "string",
      value: "hello",
    });
  });

  it("normalizes strict ISO-8601 date cells and rejects permissive date strings", async () => {
    const bytes = await writeXlsx(workbookWithCell({
      kind: "date",
      value: "2020-01-01T01:30:00+01:30",
    }));
    const pkg = await readOoxmlArchive(bytes);
    expect(new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml")))
      .toContain('<c r="A1" t="d"><v>2020-01-01T00:00:00.000</v></c>');
    await expect(readXlsx(bytes)).resolves.toMatchObject({
      workbook: {
        sheets: [{
          cells: [{ value: { kind: "date", value: "2020-01-01T00:00:00.000Z" } }],
        }],
      },
    });

    for (const value of ["2020-01-01", "January 1, 2020"]) {
      await expect(writeXlsx(workbookWithCell({ kind: "date", value })))
        .rejects.toMatchObject({ code: "invalid-file" });
    }
  });

  it("rejects non-ISO SpreadsheetML date cells on import", async () => {
    const modelValue = "2020-01-01T00:00:00.000Z";
    const serializedValue = "2020-01-01T00:00:00.000";
    const pkg = encodeXlsxCoreWorkbook(workbookWithCell({ kind: "date", value: modelValue }));
    const worksheet = new TextDecoder().decode(pkg.parts.get("xl/worksheets/sheet1.xml"));
    const malformed = createOoxmlPackage([
      ...[...pkg.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
      [
        "xl/worksheets/sheet1.xml",
        new TextEncoder().encode(worksheet.replace(serializedValue, "January 1, 2020")),
      ],
    ]);

    await expect(readXlsx(await writeOoxmlArchive(malformed)))
      .rejects.toMatchObject({ code: "invalid-file" });
  });

  it("classifies XML parser resource limits as file-too-large", async () => {
    const archive = await writeXlsx(workbookWithCell());
    const pkg = await readOoxmlArchive(archive);
    const oversizedWorksheet = new TextEncoder().encode(
      `<?xml version="1.0" encoding="UTF-8"?>`
      + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`
      + "<ignored/>".repeat(1_000_001)
      + "</worksheet>",
    );
    const oversized = createOoxmlPackage([
      ...[...pkg.parts].filter(([name]) => name !== "xl/worksheets/sheet1.xml"),
      ["xl/worksheets/sheet1.xml", oversizedWorksheet],
    ]);

    await expect(readXlsx(await writeOoxmlArchive(oversized))).rejects.toMatchObject({
      code: "file-too-large",
    });
  });

  it("classifies archive entry-count limits as file-too-large", async () => {
    const empty = new Uint8Array();
    const archive = await writeOoxmlArchive(createOoxmlPackage(
      Array.from({ length: 10_001 }, (_, index) => [
        `entries/part-${index}.xml`,
        empty,
      ]),
    ), { maxEntries: 10_001 });

    await expect(readXlsx(archive)).rejects.toMatchObject({
      code: "file-too-large",
    });
  });

  it("rejects invalid frozen-pane counts before serialization", () => {
    for (const [frozenRows, frozenColumns] of [
      [-1, 0],
      [0, -2],
      [0.5, 0],
      [1_048_576, 0],
      [0, 16_384],
    ]) {
      const workbook = workbookWithCell();
      const invalid = {
        ...workbook,
        sheets: [{ ...workbook.sheets[0]!, frozenRows, frozenColumns }],
      };
      expect(() => encodeXlsxCoreWorkbook(invalid)).toThrowError(
        expect.objectContaining({ code: "invalid-file" }),
      );
    }
  });
});
