import { describe, expect, it } from "vitest";
import { readXlsx, writeXlsx } from "../src/index";
import {
  evaluateXlsxCorpusExpectation,
  formatXlsxCorpusFailures,
  getFailingXlsxCorpusCheckKeys,
  loadXlsxCorpusFixture,
  readXlsxCorpusFixture,
} from "./xlsx-corpus-harness";
import { XLSX_CORPUS_FIXTURES } from "./xlsx-corpus-manifest";

describe("pinned XLSX corpus integrity", () => {
  for (const fixture of XLSX_CORPUS_FIXTURES) {
    it(`${fixture.id} matches its pinned upstream digest`, () => {
      expect(loadXlsxCorpusFixture(fixture).sha256).toBe(fixture.sha256);
    });
  }
});

describe("format-native XLSX import conformance ratchet", () => {
  for (const fixture of XLSX_CORPUS_FIXTURES) {
    it(`${fixture.id}: ${fixture.feature}`, async () => {
      const decoded = await readXlsxCorpusFixture(fixture);
      const checks = evaluateXlsxCorpusExpectation(decoded, fixture, "source");
      const failingKeys = getFailingXlsxCorpusCheckKeys(checks);

      expect(
        failingKeys,
        formatXlsxCorpusFailures(checks),
      ).toEqual([...fixture.expectedFailingChecks].sort());
    });
  }
});

describe("external fixtures survive the standalone XLSX writer", () => {
  for (const fixture of XLSX_CORPUS_FIXTURES) {
    if (fixture.expectedFailingChecks.length > 0) continue;

    it(`${fixture.id}: supported semantics survive export and reimport`, async () => {
      const imported = await readXlsxCorpusFixture(fixture);
      const exported = await writeXlsx(imported.workbook);
      const reparsed = await readXlsx(exported);
      const checks = evaluateXlsxCorpusExpectation(reparsed, fixture, "roundtrip");

      expect(
        getFailingXlsxCorpusCheckKeys(checks),
        formatXlsxCorpusFailures(checks),
      ).toEqual([...(fixture.expectedRoundtripFailingChecks ?? [])].sort());
    });
  }
});
