import {resolveColor, resolvedColorHex} from "@msheet/color";
import { describe, expect, it } from "vitest";
import { readXlsx } from "../src/index";
import { XLSX_CORPUS_FIXTURES } from "./xlsx-corpus-manifest";
import {
  evaluateXlsxCorpusExpectation,
  formatXlsxCorpusFailures,
  loadXlsxCorpusFixture,
} from "./xlsx-corpus-harness";

const CORE_CHECK_PREFIXES = [
  "dateSystem",
  "sheetNames",
  "cell:",
  "numberFormat:",
  "freeze:",
  "sheetVisibility:",
  "columnWidth:",
  "rowHeight:",
  "hiddenColumn:",
  "hiddenRow:",
  "borderEdges:",
  "namedRange:",
  "filter:",
  "table:",
  "conditionalFormats:",
  "dataValidation:",
  "printScaling:",
] as const;

const EXPECTED_CORE_GAPS: Readonly<Record<string, readonly string[]>> = {};

describe("XLSX format-native detailed corpus ratchet", () => {
  for (const fixture of XLSX_CORPUS_FIXTURES) {
    it(`${fixture.id}: exposes the supported native records`, async () => {
      const decoded = await readXlsx(loadXlsxCorpusFixture(fixture).bytes);
      const checks = evaluateXlsxCorpusExpectation(decoded, fixture)
        .filter((check) => CORE_CHECK_PREFIXES.some((prefix) => check.key.startsWith(prefix)));
      const failures = checks
        .filter((check) => !check.passed)
        .map((check) => check.key)
        .sort();

      expect(
        failures,
        formatXlsxCorpusFailures(checks),
      ).toEqual([...(EXPECTED_CORE_GAPS[fixture.id] ?? [])].sort());

      if (fixture.id === "apache-poi-various-data") {
        const sheet = decoded.workbook.sheets[0]!;
        const linkedCell = sheet.cells.find((cell) => cell.row === 3 && cell.col === 2)!;
        expect(decoded.workbook.styles[linkedCell.styleIndex ?? 0]?.font).toMatchObject({
          underline: true,
          color: {kind: "theme", slot: "hlink"},
        });
        expect(resolvedColorHex(resolveColor(decoded.workbook.styles[linkedCell.styleIndex ?? 0]!.font!.color!, decoded.workbook.colorTheme))).toBe("#0000ff");
        expect(sheet.hyperlinks).toContainEqual(expect.objectContaining({
          range: { start: { row: 3, col: 2 }, end: { row: 3, col: 2 } },
          externalTarget: "http://poi.apache.org/",
        }));
        expect(sheet.notes).toContainEqual({
          row: 4,
          col: 2,
          author: "Nick Burch",
          text: "Nick Burch:\nThis is a comment",
        });
        expect(sheet.notes).toContainEqual({
          row: 6,
          col: 2,
          author: "Nick Burch",
          text: "Nick Burch:\nComment #1\n",
        });
        expect(decoded.warnings).toContainEqual(expect.objectContaining({
          code: "notes",
          sheetName: "Sheet1",
        }));
      }
      if (fixture.id === "libreoffice-global-named-ranges") {
        expect(decoded.workbook.definedNames).toEqual(expect.arrayContaining([
          expect.objectContaining({ name: "Global4", expression: "{1,2,3;4,5,6}" }),
          expect.objectContaining({ name: "Global5", expression: "global6" }),
          expect.objectContaining({ name: "Local1", localSheetIndex: 0 }),
          expect.objectContaining({ name: "Local1", localSheetIndex: 1 }),
          expect.objectContaining({ name: "Local2", localSheetIndex: 1 }),
        ]));
      }
      if (fixture.id === "libreoffice-x14-data-validation") {
        const sheet = decoded.workbook.sheets[0]!;
        expect(sheet.dataValidations?.map((rule) => ({
          dialect: rule.dialect,
          type: rule.type,
          formula1: rule.formula1,
        }))).toEqual([
          { dialect: "x14", type: "list", formula1: "Sheet2!$A$2:$A$4" },
          { dialect: "x14", type: "list", formula1: "Sheet2!$B$2:$B$4" },
          { dialect: "x14", type: "list", formula1: "INDIRECT(Sheet2!$A$1)" },
          {
            dialect: "x14",
            type: "list",
            formula1: "INDIRECT(OFFSET(Sheet2!$A$1,0,1))",
          },
        ]);
      }
    });
  }
});
