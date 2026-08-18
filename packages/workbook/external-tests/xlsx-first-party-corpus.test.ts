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
      }
    });
  }
});
