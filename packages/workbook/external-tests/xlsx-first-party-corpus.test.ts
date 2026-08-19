import { describe, expect, it } from "vitest";
import { parseXlsxWorkbookFirstParty } from "../src/xlsx-first-party";
import { XLSX_CORPUS_FIXTURES } from "../src/__tests__/xlsx-corpus-manifest";
import {
  evaluateXlsxCorpusExpectation,
  formatXlsxCorpusFailures,
  loadXlsxCorpusFixture,
} from "./xlsx-corpus-harness";

const CORE_CHECK_PREFIXES = [
  "sheetNames",
  "cell:",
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

describe("first-party XLSX core corpus ratchet", () => {
  for (const fixture of XLSX_CORPUS_FIXTURES) {
    it(`${fixture.id}: opens and preserves the core semantic slice`, async () => {
      const parsed = await parseXlsxWorkbookFirstParty(
        loadXlsxCorpusFixture(fixture).bytes,
      );
      const checks = evaluateXlsxCorpusExpectation(parsed, fixture)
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
        const sheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;
        expect(sheet.cells["3,2"]?.format).toMatchObject({
          underline: true,
          textColor: "#0000ff",
        });
        expect(sheet.cells["3,2"]?.hyperlink).toEqual({
          kind: "external",
          target: "http://poi.apache.org/",
        });
        expect(sheet.cells["4,2"]?.note).toEqual({
          author: "Nick Burch",
          text: "Nick Burch:\nThis is a comment",
        });
        expect(sheet.cells["6,2"]?.note).toEqual({
          author: "Nick Burch",
          text: "Nick Burch:\nComment #1\n",
        });
        expect(parsed.warnings).toContainEqual(expect.objectContaining({
          code: "notes",
          sheetName: "Sheet1",
        }));
      }
      if (fixture.id === "libreoffice-global-named-ranges") {
        expect(parsed.state.namedRanges).toMatchObject({
          GLOBAL4: {
            name: "Global4",
            refersTo: "={1,2,3;4,5,6}",
            scope: { kind: "workbook" },
          },
          GLOBAL5: {
            name: "Global5",
            refersTo: "=global6",
            scope: { kind: "workbook" },
          },
          "worksheet:sheet-1:LOCAL1": {
            name: "Local1",
            sheetId: "sheet-1",
            start: { row: 2, col: 0 },
            scope: { kind: "worksheet", sheetId: "sheet-1" },
          },
          "worksheet:sheet-2:LOCAL1": {
            name: "Local1",
            sheetId: "sheet-1",
            start: { row: 4, col: 0 },
            scope: { kind: "worksheet", sheetId: "sheet-2" },
          },
          "worksheet:sheet-2:LOCAL2": {
            name: "Local2",
            sheetId: "sheet-2",
            start: { row: 1, col: 0 },
            scope: { kind: "worksheet", sheetId: "sheet-2" },
          },
        });
      }
      if (fixture.id === "libreoffice-x14-data-validation") {
        const sheet = parsed.state.sheets[parsed.state.sheetOrder[0]!]!;
        expect(sheet.dataValidationRules?.map((rule) => rule.condition)).toEqual([
          {
            kind: "list",
            source: {
              kind: "range",
              sheetId: "sheet-2",
              range: { start: { row: 1, col: 0 }, end: { row: 3, col: 0 } },
            },
          },
          {
            kind: "list",
            source: {
              kind: "range",
              sheetId: "sheet-2",
              range: { start: { row: 1, col: 1 }, end: { row: 3, col: 1 } },
            },
          },
          { kind: "list", source: { kind: "namedRange", name: "col1name" } },
          { kind: "list", source: { kind: "namedRange", name: "col2name" } },
        ]);
        expect(parsed.warnings).toContainEqual(expect.objectContaining({
          code: "data-validation",
          sheetName: "Sheet1",
        }));
      }
    });
  }
});
