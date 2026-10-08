import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { isDeepStrictEqual } from "node:util";
import { coordToLabel, labelToCoord } from "../src/spreadsheet-primitives";
import {
  readXlsx,
  type DecodedXlsxWorkbook,
  type XlsxCoreCellRecord,
  type XlsxCoreMergeRecord,
  type XlsxCoreWorksheetRecord,
} from "../src/index";
import {
  XLSX_CORPUS_FIXTURES,
  type XlsxCorpusFixture,
} from "./xlsx-corpus-manifest";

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
    `../test-data/xlsx-corpus/${fixture.source}/${fixture.file}`,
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

export async function readXlsxCorpusFixture(
  fixture: XlsxCorpusFixture,
): Promise<DecodedXlsxWorkbook> {
  return readXlsx(loadXlsxCorpusFixture(fixture).bytes);
}

function getSheet(
  decoded: DecodedXlsxWorkbook,
  name: string,
): XlsxCoreWorksheetRecord | undefined {
  return decoded.workbook.sheets.find((sheet) => sheet.name === name);
}

function rangeToLabel(range: XlsxCoreMergeRecord | undefined): string | undefined {
  if (!range) return undefined;
  return `${coordToLabel(range.start)}:${coordToLabel(range.end)}`;
}

function cellToInput(cell: XlsxCoreCellRecord | undefined): string | undefined {
  if (!cell) return undefined;
  if (cell.formula?.expression !== undefined && cell.formula.expression !== null) {
    return `=${cell.formula.expression}`;
  }
  const value = cell.value;
  if (!value) return undefined;
  switch (value.kind) {
    case "boolean":
      return value.value ? "TRUE" : "FALSE";
    case "number":
      return String(value.value);
    case "date":
    case "error":
    case "string":
      return value.value;
  }
}

function findCell(
  sheet: XlsxCoreWorksheetRecord | undefined,
  row: number,
  col: number,
): XlsxCoreCellRecord | undefined {
  return sheet?.cells.find((cell) => cell.row === row && cell.col === col);
}

function findColumn(
  sheet: XlsxCoreWorksheetRecord | undefined,
  index: number,
) {
  return sheet?.columns.find((column) => index >= column.min && index <= column.max);
}

function findRow(
  sheet: XlsxCoreWorksheetRecord | undefined,
  index: number,
) {
  return sheet?.rows.find((row) => row.index === index);
}

function excelColumnWidthToPixels(width: number | undefined): number | undefined {
  return width === undefined ? undefined : Math.max(1, Math.round(width * 7 + 5));
}

function pointsToPixels(height: number | undefined): number | undefined {
  return height === undefined ? undefined : Math.max(1, Math.round(height * 96 / 72));
}

function parseConcreteDefinedName(expression: string): {
  sheet: string;
  range: string;
} | undefined {
  const match = expression.replace(/^=/, "").match(
    /^(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Za-z]+)\$?(\d+)(?::\$?([A-Za-z]+)\$?(\d+))?$/,
  );
  if (!match) return undefined;
  const sheet = (match[1] ?? match[2])?.replace(/''/g, "'");
  const start = `${match[3]?.toUpperCase()}${match[4]}`;
  const end = match[5] && match[6]
    ? `${match[5].toUpperCase()}${match[6]}`
    : start;
  return sheet ? { sheet, range: `${start}:${end}` } : undefined;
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
  decoded: DecodedXlsxWorkbook,
  fixture: XlsxCorpusFixture,
  phase: "source" | "roundtrip" = "source",
): XlsxCorpusCheckResult[] {
  const checks: XlsxCorpusCheckResult[] = [];
  const { expectation } = fixture;

  if (expectation.dateSystem) {
    addCheck(checks, "dateSystem", expectation.dateSystem, decoded.workbook.dateSystem);
  }

  if (expectation.sheetNames) {
    addCheck(
      checks,
      "sheetNames",
      expectation.sheetNames,
      decoded.workbook.sheets.map((sheet) => sheet.name),
    );
  }

  for (const expected of expectation.cells ?? []) {
    const coord = labelToCoord(expected.address);
    const actual = coord
      ? cellToInput(findCell(getSheet(decoded, expected.sheet), coord.row, coord.col))
      : undefined;
    addCheck(checks, `cell:${expected.sheet}!${expected.address}`, expected.input, actual);
  }

  for (const expected of expectation.cellNumberFormats ?? []) {
    const coord = labelToCoord(expected.address);
    const cell = coord
      ? findCell(getSheet(decoded, expected.sheet), coord.row, coord.col)
      : undefined;
    const actual = decoded.workbook.styles[cell?.styleIndex ?? 0]?.numberFormat;
    addCheck(
      checks,
      `numberFormat:${expected.sheet}!${expected.address}`,
      expected.numberFormat,
      actual,
    );
  }

  for (const expected of expectation.filterRanges ?? []) {
    const actual = rangeToLabel(getSheet(decoded, expected.sheet)?.autoFilter?.range);
    addCheck(checks, `filter:${expected.sheet}`, expected.range, actual);
  }

  for (const expected of expectation.freezePanes ?? []) {
    const sheet = getSheet(decoded, expected.sheet);
    addCheck(
      checks,
      `freeze:${expected.sheet}`,
      { rows: expected.rows, columns: expected.columns },
      sheet
        ? { rows: sheet.frozenRows, columns: sheet.frozenColumns }
        : undefined,
    );
  }

  for (const expected of expectation.printScaling ?? []) {
    const scaling = getSheet(decoded, expected.sheet)?.printSettings?.scaling;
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
    const count = getSheet(decoded, expected.sheet)?.conditionalFormats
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
      excelColumnWidthToPixels(findColumn(getSheet(decoded, expected.sheet), expected.index)?.width),
      expected.tolerance ?? 0,
    );
  }

  for (const expected of expectation.rowHeights ?? []) {
    addApproximateCheck(
      checks,
      `rowHeight:${expected.sheet}:${expected.index}`,
      expected.pixels,
      pointsToPixels(findRow(getSheet(decoded, expected.sheet), expected.index)?.height),
      expected.tolerance ?? 0,
    );
  }

  for (const expected of expectation.hiddenColumns ?? []) {
    addCheck(
      checks,
      `hiddenColumn:${expected.sheet}:${expected.index}`,
      expected.hidden,
      findColumn(getSheet(decoded, expected.sheet), expected.index)?.hidden ?? false,
    );
  }

  for (const expected of expectation.hiddenRows ?? []) {
    addCheck(
      checks,
      `hiddenRow:${expected.sheet}:${expected.index}`,
      expected.hidden,
      findRow(getSheet(decoded, expected.sheet), expected.index)?.hidden ?? false,
    );
  }

  for (const expected of expectation.tables ?? []) {
    const containingSheet = decoded.workbook.sheets.find((sheet) => (
      sheet.tables?.some((table) => table.name === expected.name)
    ));
    const table = containingSheet?.tables?.find((candidate) => candidate.name === expected.name);
    const actual = table
      ? {
          name: table.name,
          sheet: containingSheet?.name,
          range: rangeToLabel(table.range),
          showTotals: table.showTotals,
          columns: table.columns.map((column) => ({
            name: column.name,
            ...(column.totalFunction
              ? {
                  totalFunction: column.totalFunction === "custom"
                    ? "none"
                    : column.totalFunction,
                }
              : {}),
            ...(column.totalFormula
              ? {
                  customFormula: column.totalFormula.startsWith("=")
                    ? column.totalFormula
                    : `=${column.totalFormula}`,
                }
              : {}),
          })),
        }
      : undefined;
    addCheck(checks, `table:${expected.name}`, expected, actual);
  }

  for (const expected of expectation.sheetVisibilities ?? []) {
    addCheck(
      checks,
      `sheetVisibility:${expected.sheet}`,
      expected.visibility,
      getSheet(decoded, expected.sheet)?.visibility,
    );
  }

  for (const expected of expectation.namedRanges ?? []) {
    const definedName = decoded.workbook.definedNames?.find(
      (candidate) => candidate.name.toLowerCase() === expected.name.toLowerCase(),
    );
    const concrete = definedName
      ? parseConcreteDefinedName(definedName.expression)
      : undefined;
    const actual = definedName && concrete
      ? { name: definedName.name, ...concrete }
      : undefined;
    addCheck(checks, `namedRange:${expected.name}`, expected, actual);
  }

  for (const expected of expectation.dataValidationCounts ?? []) {
    const count = getSheet(decoded, expected.sheet)?.dataValidations?.length ?? 0;
    addCheck(checks, `dataValidation:${expected.sheet}`, expected.count, count);
  }

  for (const expected of expectation.minimumBorderEdges ?? []) {
    const sheet = getSheet(decoded, expected.sheet);
    const count = sheet?.cells.reduce((total, cell) => {
      const border = decoded.workbook.styles[cell.styleIndex ?? 0]?.border;
      return total + (border
        ? [border.top, border.right, border.bottom, border.left]
            .filter((side) => side !== undefined).length
        : 0);
    }, 0) ?? 0;
    checks.push({
      key: `borderEdges:${expected.sheet}`,
      expected: `>= ${expected.count}`,
      actual: count,
      passed: count >= expected.count,
    });
  }

  if (phase === "source") {
    const warningCodes = new Set(decoded.warnings.map((warning) => warning.code));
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
