import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { workbookXlsxAdapter } from "../src/index";

function corpusFixture(source: string, file: string): Uint8Array {
  return readFileSync(fileURLToPath(new URL(
    `../../xlsx/test-data/xlsx-corpus/${source}/${file}`,
    import.meta.url,
  )));
}

describe("WorkbookXlsxAdapter external-fixture smoke coverage", () => {
  it("maps Excel hyperlink and note records into the canonical document", async () => {
    const imported = await workbookXlsxAdapter.import(
      corpusFixture("apache-poi", "WithVariousData.xlsx"),
    );
    const sheet = imported.document.sheets[imported.document.sheetOrder[0]!]!;

    expect(sheet.cells["3,2"]).toMatchObject({
      input: "Link to http://poi.apache.org/",
      hyperlink: { kind: "external", target: "http://poi.apache.org/" },
    });
    expect(sheet.cells["4,2"]?.note).toEqual({
      author: "Nick Burch",
      text: "Nick Burch:\nThis is a comment",
    });
  });

  it("maps a LibreOffice table and its total formulas", async () => {
    const imported = await workbookXlsxAdapter.import(
      corpusFixture("libreoffice", "TableStyleTest.xlsx"),
    );
    const table = Object.values(imported.document.tables ?? {})
      .find((candidate) => candidate.name === "Table2");

    expect(table).toMatchObject({
      name: "Table2",
      showTotals: true,
      columns: [
        { name: "A" },
        {
          name: "B",
          total: {
            function: "none",
            customFormula: "=COUNTIF(Table2[B],\">5\")",
          },
        },
        { name: "C", total: { function: "average" } },
      ],
    });
  });

  it("maps externally-authored worksheet visibility", async () => {
    const imported = await workbookXlsxAdapter.import(
      corpusFixture("apache-poi", "TwoSheetsOneHidden.xlsx"),
    );
    const sheets = imported.document.sheetOrder.map(
      (sheetId) => imported.document.sheets[sheetId],
    );

    expect(sheets.map((sheet) => ({ name: sheet?.name, visibility: sheet?.visibility })))
      .toEqual([
        { name: "Sheet1", visibility: "hidden" },
        { name: "Sheet2", visibility: "visible" },
      ]);
  });

  it("interprets native date-system records as workbook date inputs", async () => {
    const imported = await workbookXlsxAdapter.import(
      corpusFixture("libreoffice", "tdf165180_date1904.xlsx"),
    );
    const sheet = imported.document.sheets[imported.document.sheetOrder[0]!]!;

    expect(sheet.cells["0,0"]?.input).toBe("1904-03-01T00:00:00.000Z");
  });

  it("owns the intentional approximation from XLSX dimensions to workbook pixels", async () => {
    const imported = await workbookXlsxAdapter.import(
      corpusFixture("apache-poi", "WidthsAndHeights.xlsx"),
    );
    const sheet = imported.document.sheets[imported.document.sheetOrder[0]!]!;

    expect(sheet.columnWidths[0]).toBeCloseTo(145, 0);
    expect(sheet.rowHeights[0]).toBeCloseTo(50, 0);
    expect(imported.diagnostics).toContainEqual(expect.objectContaining({
      code: "dimensions-approximated",
      sheetName: "Sheet1",
    }));
  });
});
