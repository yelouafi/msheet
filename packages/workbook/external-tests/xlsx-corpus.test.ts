import { describe, expect, it } from "vitest";
import { parseXlsxWorkbook, serializeXlsxWorkbook } from "../src/xlsx-workbook";
import {
  evaluateXlsxCorpusExpectation,
  formatXlsxCorpusFailures,
  getFailingXlsxCorpusCheckKeys,
  loadXlsxCorpusFixture,
  parseXlsxCorpusFixture,
} from "./xlsx-corpus-harness";
import { XLSX_CORPUS_FIXTURES } from "../src/__tests__/xlsx-corpus-manifest";

describe("pinned XLSX corpus integrity", () => {
  for (const fixture of XLSX_CORPUS_FIXTURES) {
    it(`${fixture.id} matches its pinned upstream digest`, () => {
      expect(loadXlsxCorpusFixture(fixture).sha256).toBe(fixture.sha256);
    });
  }
});

describe("independent XLSX import conformance ratchet", () => {
  for (const fixture of XLSX_CORPUS_FIXTURES) {
    it(`${fixture.id}: ${fixture.feature}`, async () => {
      const parsed = await parseXlsxCorpusFixture(fixture);
      const checks = evaluateXlsxCorpusExpectation(parsed, fixture, "source");
      const failingKeys = getFailingXlsxCorpusCheckKeys(checks);

      expect(
        failingKeys,
        formatXlsxCorpusFailures(checks),
      ).toEqual([...fixture.expectedFailingChecks].sort());
    });
  }
});

describe("passing external fixtures survive the msheet XLSX writer", () => {
  for (const fixture of XLSX_CORPUS_FIXTURES) {
    if (fixture.expectedFailingChecks.length > 0) continue;

    it(`${fixture.id}: supported semantics survive export and reimport`, async () => {
      const imported = await parseXlsxCorpusFixture(fixture);
      const exported = await serializeXlsxWorkbook(imported.state);
      const reparsed = await parseXlsxWorkbook(exported.bytes);
      const checks = evaluateXlsxCorpusExpectation(reparsed, fixture, "roundtrip");

      expect(
        getFailingXlsxCorpusCheckKeys(checks),
        formatXlsxCorpusFailures(checks),
      ).toEqual([...(fixture.expectedRoundtripFailingChecks ?? [])].sort());
    });
  }
});
