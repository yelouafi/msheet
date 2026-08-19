import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { isDeepStrictEqual } from "node:util";
import { coordToLabel, labelToCoord } from "@msheet/core/cell-address";
import type { CellRange, Worksheet } from "@msheet/core/types";
import {
  parseXlsxWorkbook,
  type ParsedXlsxWorkbook,
} from "../src/xlsx-workbook";
import {
  XLSX_CORPUS_FIXTURES,
  type XlsxCorpusFixture,
} from "../src/__tests__/xlsx-corpus-manifest";

export interface XlsxCorpusCheckResult {
  key: string;
  expected: unknown;
  actual: unknown;
  passed: boolean;
}

export interface LoadedXlsxCorpusFixture {
  bytes: Uint8Array;
  path: string;
  sha256: string;
}

function fixtureUrl(fixture: XlsxCorpusFixture): URL {
  return new URL(
    `../src/__tests__/fixtures/xlsx-corpus/${fixture.source}/${fixture.file}`,
    import.meta.url,
  );
}

export function loadXlsxCorpusFixture(
  fixture: XlsxCorpusFixture,
): LoadedXlsxCorpusFixture {
  const path = fileURLToPath(fixtureUrl(fixture));
  const bytes = readFileSync(path);
  return {
    bytes,
    path,
    sha256: createHash("sha256").update(bytes).digest("hex"),
  };
}

export async function parseXlsxCorpusFixture(
  fixture: XlsxCorpusFixture,
): Promise<ParsedXlsxWorkbook> {
  return parseXlsxWorkbook(loadXlsxCorpusFixture(fixture).bytes);
}

function getSheet(
  parsed: ParsedXlsxWorkbook,
  name: string,
): Worksheet | undefined {
  return parsed.state.sheetOrder
    .map((sheetId) => parsed.state.sheets[sheetId])
    .find((sheet) => sheet?.name === name);
}

function rangeToLabel(range: CellRange | undefined): string | undefined {
  if (!range) return undefined;
  return `${coordToLabel(range.start)}:${coordToLabel(range.end)}`;
}

function addCheck(
  checks: XlsxCorpusCheckResult[],
  key: string,
  expected: unknown,
  actual: unknown,
): void {
  checks.push({
    key,
    expected,
    actual,
    passed: isDeepStrictEqual(actual, expected),
  });
}

function addApproximateCheck(
  checks: XlsxCorpusCheckResult[],
  key: string,
  expected: number,
  actual: number | undefined,
  tolerance: number,
): void {
  checks.push({
    key,
    expected: `${expected} ± ${tolerance}`,
    actual,
    passed: actual !== undefined && Math.abs(actual - expected) <= tolerance,
  });
}

export function evaluateXlsxCorpusExpectation(
  parsed: ParsedXlsxWorkbook,
  fixture: XlsxCorpusFixture,
  phase: "source" | "roundtrip" = "source",
): XlsxCorpusCheckResult[] {
  const checks: XlsxCorpusCheckResult[] = [];
  const { expectation } = fixture;

  if (expectation.sheetNames) {
    addCheck(
      checks,
      "sheetNames",
      expectation.sheetNames,
      parsed.state.sheetOrder.map((sheetId) => parsed.state.sheets[sheetId]?.name),
    );
  }

  for (const expected of expectation.cells ?? []) {
    const coord = labelToCoord(expected.address);
    const actual = coord
      ? getSheet(parsed, expected.sheet)?.cells[`${coord.row},${coord.col}`]?.input
      : undefined;
    addCheck(checks, `cell:${expected.sheet}!${expected.address}`, expected.input, actual);
  }

  for (const expected of expectation.filterRanges ?? []) {
    const actual = rangeToLabel(getSheet(parsed, expected.sheet)?.filters?.range);
    addCheck(checks, `filter:${expected.sheet}`, expected.range, actual);
  }

  for (const expected of expectation.freezePanes ?? []) {
    const sheet = getSheet(parsed, expected.sheet);
    addCheck(
      checks,
      `freeze:${expected.sheet}`,
      { rows: expected.rows, columns: expected.columns },
      sheet
        ? { rows: sheet.frozenRows ?? 0, columns: sheet.frozenColumns ?? 0 }
        : undefined,
    );
  }

  for (const expected of expectation.printScaling ?? []) {
    const scaling = getSheet(parsed, expected.sheet)?.printSettings?.scaling;
    addCheck(
      checks,
      `printScaling:${expected.sheet}`,
      expected,
      scaling
        ? {
            sheet: expected.sheet,
            kind: scaling.kind,
            ...(scaling.kind === "percentage"
              ? { percentage: scaling.percentage }
              : {}),
          }
        : undefined,
    );
  }

  for (const expected of expectation.conditionalFormats ?? []) {
    const count = getSheet(parsed, expected.sheet)?.conditionalFormats
      ?.filter((rule) => (
        rule.condition.type === expected.type
        && (
          !expected.range
          || rule.ranges.some((range) => rangeToLabel(range) === expected.range)
        )
      )).length ?? 0;
    addCheck(
      checks,
      `conditionalFormats:${expected.sheet}:${expected.type}${
        expected.range ? `:${expected.range}` : ""
      }`,
      expected.count,
      count,
    );
  }

  for (const expected of expectation.columnWidths ?? []) {
    addApproximateCheck(
      checks,
      `columnWidth:${expected.sheet}:${expected.index}`,
      expected.pixels,
      getSheet(parsed, expected.sheet)?.columnWidths[expected.index],
      expected.tolerance ?? 0,
    );
  }

  for (const expected of expectation.rowHeights ?? []) {
    addApproximateCheck(
      checks,
      `rowHeight:${expected.sheet}:${expected.index}`,
      expected.pixels,
      getSheet(parsed, expected.sheet)?.rowHeights[expected.index],
      expected.tolerance ?? 0,
    );
  }

  for (const expected of expectation.hiddenColumns ?? []) {
    addCheck(
      checks,
      `hiddenColumn:${expected.sheet}:${expected.index}`,
      expected.hidden,
      getSheet(parsed, expected.sheet)?.hiddenColumns?.[expected.index] ?? false,
    );
  }

  for (const expected of expectation.hiddenRows ?? []) {
    addCheck(
      checks,
      `hiddenRow:${expected.sheet}:${expected.index}`,
      expected.hidden,
      getSheet(parsed, expected.sheet)?.hiddenRows?.[expected.index] ?? false,
    );
  }

  for (const expected of expectation.tables ?? []) {
    const table = Object.values(parsed.state.tables ?? {})
      .find((candidate) => candidate.name === expected.name);
    const sheet = table ? parsed.state.sheets[table.sheetId] : undefined;
    const actual = table
      ? {
          name: table.name,
          sheet: sheet?.name,
          range: rangeToLabel(table.range),
          showTotals: table.showTotals,
          columns: table.columns.map((column) => ({
            name: column.name,
            ...(column.total ? { totalFunction: column.total.function } : {}),
            ...(column.total?.customFormula
              ? { customFormula: column.total.customFormula }
              : {}),
          })),
        }
      : undefined;
    addCheck(checks, `table:${expected.name}`, expected, actual);
  }

  for (const expected of expectation.sheetVisibilities ?? []) {
    const sheet = getSheet(parsed, expected.sheet);
    const actual = sheet ? sheet.visibility ?? "visible" : undefined;
    addCheck(
      checks,
      `sheetVisibility:${expected.sheet}`,
      expected.visibility,
      actual,
    );
  }

  for (const expected of expectation.namedRanges ?? []) {
    const namedRange = Object.values(parsed.state.namedRanges ?? {})
      .find((candidate) => candidate.name.toLowerCase() === expected.name.toLowerCase());
    const sheet = namedRange ? parsed.state.sheets[namedRange.sheetId] : undefined;
    const actual = namedRange
      ? {
          name: namedRange.name,
          sheet: sheet?.name,
          range: rangeToLabel(namedRange),
        }
      : undefined;
    addCheck(checks, `namedRange:${expected.name}`, expected, actual);
  }

  for (const expected of expectation.dataValidationCounts ?? []) {
    const count = getSheet(parsed, expected.sheet)?.dataValidationRules?.length ?? 0;
    addCheck(checks, `dataValidation:${expected.sheet}`, expected.count, count);
  }

  for (const expected of expectation.minimumBorderEdges ?? []) {
    const count = Object.keys(getSheet(parsed, expected.sheet)?.borderEdges ?? {}).length;
    checks.push({
      key: `borderEdges:${expected.sheet}`,
      expected: `>= ${expected.count}`,
      actual: count,
      passed: count >= expected.count,
    });
  }

  if (phase === "source") {
    const warningCodes = new Set(parsed.warnings.map((warning) => warning.code));
    for (const code of expectation.sourceWarningCodes ?? []) {
      addCheck(checks, `warning:${code}`, true, warningCodes.has(code));
    }
  }

  return checks;
}

export function getFailingXlsxCorpusCheckKeys(
  checks: readonly XlsxCorpusCheckResult[],
): string[] {
  return checks
    .filter((check) => !check.passed)
    .map((check) => check.key)
    .sort();
}

export function formatXlsxCorpusFailures(
  checks: readonly XlsxCorpusCheckResult[],
): string {
  return checks
    .filter((check) => !check.passed)
    .map((check) => (
      `${check.key}: expected ${JSON.stringify(check.expected)}, got ${JSON.stringify(check.actual)}`
    ))
    .join("\n");
}

export const PASSING_XLSX_CORPUS_FIXTURES = XLSX_CORPUS_FIXTURES
  .filter((fixture) => (
    fixture.expectedFailingChecks.length === 0
    && (fixture.expectedRoundtripFailingChecks?.length ?? 0) === 0
  ));
