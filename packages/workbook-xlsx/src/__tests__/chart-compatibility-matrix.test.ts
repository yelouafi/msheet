import { readOoxmlArchive, writeOoxmlArchive } from "@msheet/ooxml";
import type { ChartSheetObjectSpec, ChartType } from "@msheet/core/types";
import {
  decodeXlsxCoreWorkbook,
  encodeXlsxCoreWorkbook,
  type XlsxCoreChartRecord,
  type XlsxCoreWorkbookRecord,
} from "@msheet/xlsx";
import {createPivotRangeSource} from "@msheet/pivot";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {serializeRuntimeXlsxWorkbook, parseRuntimeXlsxWorkbook} from "../runtime";
import { describe, expect, it, afterEach } from "vitest";
import { parseXlsxWorkbook } from "../index";

type Runtime = ReturnType<typeof createWorkbookRuntime>;
const runtimes: Runtime[] = [];
function create(options = {}) {const runtime = createWorkbookRuntime(options, error => {throw error;}); runtimes.push(runtime); return runtime;}
async function commit(runtime: Runtime, command: WorkbookCommand) {
  expect(await runtime.execute(command)).toMatchObject({status: "committed"});
}
async function exportFixture(runtime: Runtime) {
  const before = runtime.snapshot(), document = before.document();
  const exported = await serializeRuntimeXlsxWorkbook(document);
  expect(runtime.snapshot()).toBe(before);
  expect(runtime.snapshot().document()).toEqual(document);
  return exported;
}
async function parseFixture(bytes: Uint8Array) {
  const original = bytes.slice(), parsed = await parseXlsxWorkbook(bytes);
  const current = await parseRuntimeXlsxWorkbook(bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  expect(current.warnings).toEqual(parsed.warnings);
  const loaded = loadWorkbookRuntime(current.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().document()).toEqual(current.document);}
  finally {loaded.runtime.dispose();}
  expect(bytes).toEqual(original);
  return parsed;
}

type CompatibilityDisposition =
  | "preserved"
  | "normalized-with-warning"
  | "omitted-with-warning";

interface WarningSnapshot {
  readonly stage: "export" | "import";
  readonly code: string;
  readonly message: string;
  readonly sheetName?: string;
}

interface CompatibilityObservation {
  readonly disposition: CompatibilityDisposition;
  readonly details: unknown;
  readonly warnings: readonly WarningSnapshot[];
}

interface CompatibilityFixture {
  readonly boundary: string;
  readonly direction: "export" | "import" | "round-trip";
  readonly family: "Pie" | "Doughnut" | "Scatter" | "PivotChart" | "axis";
  readonly expected: CompatibilityObservation;
  readonly run: () => Promise<CompatibilityObservation>;
}

const PIE_EXPORT_WARNING =
  "A Pie chart with multiple series was exported using only its first series; Pie charts are single-series.";
const PIE_IMPORT_WARNING =
  "A Pie chart with multiple series was imported using only its first series; Pie charts are single-series.";
const SCATTER_FALLBACK_WARNING =
  "A Scatter chart with non-numeric fallback categories was not exported because XLSX requires numeric x-values.";
const PIVOT_SCATTER_WARNING =
  "Scatter and Bubble PivotCharts are not supported by Excel and were not exported.";

function warningsAt(
  stage: WarningSnapshot["stage"],
  warnings: readonly { code: string; message: string; sheetName?: string }[],
): WarningSnapshot[] {
  return warnings.map((warning) => ({ stage, ...warning }));
}

function classifyArtifact(present: boolean, unchanged: boolean): CompatibilityDisposition {
  if (!present) return "omitted-with-warning";
  return unchanged ? "preserved" : "normalized-with-warning";
}

/** A Doughnut category's line spans its label and both ring values. */
const doughnutLine = (row: number) => ({range: {start: {row, col: 0}, end: {row, col: 2}}, sheetId: "sheet-1"});
async function rangeChartFixture(options: {
  readonly categories: readonly string[];
  readonly chart?: Omit<ChartSheetObjectSpec, "source" | "type">;
  readonly series: readonly { name: string; values: readonly string[] }[];
  readonly type: ChartType;
}) {
  const runtime = create(), sheetId = "sheet-1";
  await commit(runtime, {kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Category"},
    ...options.categories.map((input, row) => ({row: row + 1, col: 0, input})),
    ...options.series.flatMap((series, seriesIndex) => [
      {row: 0, col: seriesIndex + 1, input: series.name},
      ...series.values.map((input, row) => ({row: row + 1, col: seriesIndex + 1, input})),
    ]),
  ]});
  await commit(runtime, {kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 0,
    anchor: {cell: {row: 0, col: options.series.length + 2}, offsetX: 0, offsetY: 0, width: 420, height: 260},
    chart: {source: {kind: "range", orientation: "columns", range: {
      start: {row: 0, col: 0}, end: {row: options.categories.length, col: options.series.length}}, sheetId},
      type: options.type, ...options.chart},
  }});
  return runtime;
}

function coreChartWorkbook(chart: XlsxCoreChartRecord): XlsxCoreWorkbookRecord {
  return {
    calculationMode: "automatic",
    dateSystem: "1900",
    fullCalculationOnLoad: true,
    sheets: [{
      cells: [
        { row: 0, col: 0, value: { kind: "string", value: "Category" } },
        { row: 0, col: 1, value: { kind: "string", value: "First" } },
        { row: 0, col: 2, value: { kind: "string", value: "Second" } },
        { row: 1, col: 0, value: { kind: "string", value: "A" } },
        { row: 1, col: 1, value: { kind: "number", value: 10 } },
        { row: 1, col: 2, value: { kind: "number", value: 30 } },
        { row: 2, col: 0, value: { kind: "string", value: "B" } },
        { row: 2, col: 1, value: { kind: "number", value: 20 } },
        { row: 2, col: 2, value: { kind: "number", value: 40 } },
      ],
      charts: [chart],
      columns: [],
      frozenColumns: 0,
      frozenRows: 0,
      merges: [],
      name: "Charts",
      rows: [],
      showGridlines: true,
      visibility: "visible",
    }],
    styles: [{}],
  };
}

function twoSeriesCoreChart(type: "pie" | "doughnut"): XlsxCoreChartRecord {
  const range = (col: number) => ({
    range: { start: { row: 1, col }, end: { row: 2, col } },
    sheetIndex: 0,
  });
  return {
    anchor: { col: 4, height: 240, offsetX: 0, offsetY: 0, row: 0, width: 400 },
    name: type === "pie" ? "Pie" : "Doughnut",
    series: [1, 2].map((col) => ({
      categorySource: range(0),
      name: col === 1 ? "First" : "Second",
      valuesSource: range(col),
    })),
    showCategoryAxis: false,
    showGridlines: false,
    showLegend: true,
    showTitle: true,
    showValueAxis: false,
    type,
    zIndex: 1,
  };
}

async function pivotChartFixture(type: ChartType) {
  let runtime = create({cols: 14, rows: 30});
  const sourceSheetId = "sheet-1", reportSheetId = "sheet-2", sourceId = "compatibility-pivot-source";
  await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
  await commit(runtime, {kind: "cells.write", sheetId: sourceSheetId, writes: [
    ["Region", "Product", "Sales"], ["East", "Apples", "10"], ["East", "Pears", "20"], ["West", "Apples", "5"],
  ].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  document.pivotSources[sourceId] = createPivotRangeSource({id: sourceId, sheetId: sourceSheetId,
    range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}});
  const loaded = loadWorkbookRuntime(document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  runtime = loaded.runtime; runtimes.push(runtime);
  await commit(runtime, {kind: "pivot.create", name: "PivotTable1", sheetId: reportSheetId, anchor: {row: 2, col: 0},
    source: {kind: "existing", sourceId}, definition: {columnFieldIds: [sourceId + ":field:2"], filters: [],
      measures: [{caption: "Sum of Sales", id: "sales-sum", sourceFieldId: sourceId + ":field:3", summarizeBy: "sum"}],
      repeatItemLabels: false, rowFieldIds: [sourceId + ":field:1"]}});
  const pivotTableId = Object.keys(runtime.snapshot().document().pivotTables)[0];
  await commit(runtime, {kind: "chart.create", definition: {sheetId: reportSheetId, name: "PivotChart 1", zIndex: 0,
    anchor: {cell: {row: 2, col: 6}, offsetX: 0, offsetY: 0, width: 420, height: 260},
    chart: {type, pivotChart: true, source: {kind: "pivotTableResult", pivotTableId, orientation: "columns"}}}});
  return runtime;
}

const compatibilityMatrix: readonly CompatibilityFixture[] = [{
  boundary: "all concentric rings and their global category styles remain authored",
  direction: "round-trip",
  family: "Doughnut",
  expected: {
    details: {
      categoryStyles: [
        { fill: { color: "#ff0000" }, sourceLine: doughnutLine(1) },
        { fill: { color: "#00ff00" }, sourceLine: doughnutLine(2) },
      ],
      pointStyleNodes: 4,
      seriesCount: 2,
    },
    disposition: "preserved",
    warnings: [],
  },
  run: async () => {
    const runtime = await rangeChartFixture({
      categories: ["A", "B"],
      chart: {
        categoryStyles: [
          { fill: { color: "#ff0000" }, sourceLine: doughnutLine(1) },
          { fill: { color: "#00ff00" }, sourceLine: doughnutLine(2) },
        ],
      },
      series: [
        { name: "Inner", values: ["10", "20"] },
        { name: "Outer", values: ["30", "40"] },
      ],
      type: "doughnut",
    });
    const exported = await exportFixture(runtime);
    const archive = await readOoxmlArchive(exported.bytes);
    const xml = new TextDecoder().decode(archive.parts.get("xl/charts/chart1.xml"));
    const imported = await parseFixture(exported.bytes);
    const chart = Object.values(imported.state.sheetObjects ?? {})[0]?.chart;
    const seriesCount = chart?.series?.length ?? 0;
    const categoryStyles = chart?.categoryStyles ?? [];
    const categoryStylesPreserved = JSON.stringify(categoryStyles) === JSON.stringify([
      { fill: { color: "#ff0000" }, sourceLine: doughnutLine(1) },
      { fill: { color: "#00ff00" }, sourceLine: doughnutLine(2) },
    ]);
    return {
      details: {
        categoryStyles,
        pointStyleNodes: xml.match(/<c:dPt>/g)?.length ?? 0,
        seriesCount,
      },
      disposition: classifyArtifact(
        Boolean(chart),
        seriesCount === 2 && categoryStylesPreserved,
      ),
      warnings: [
        ...warningsAt("export", exported.warnings),
        ...warningsAt("import", imported.warnings),
      ],
    };
  },
}, {
  boundary: "multi-series export keeps only the first Pie series",
  direction: "round-trip",
  family: "Pie",
  expected: {
    details: { seriesCount: 1 },
    disposition: "normalized-with-warning",
    warnings: [{
      code: "charts",
      message: PIE_EXPORT_WARNING,
      sheetName: "Sheet1",
      stage: "export",
    }],
  },
  run: async () => {
    const runtime = await rangeChartFixture({
      categories: ["A", "B"],
      series: [
        { name: "First", values: ["10", "20"] },
        { name: "Second", values: ["30", "40"] },
      ],
      type: "pie",
    });
    const exported = await exportFixture(runtime);
    const imported = await parseFixture(exported.bytes);
    const chart = Object.values(imported.state.sheetObjects ?? {})[0]?.chart;
    const seriesCount = chart?.series?.length ?? 0;
    return {
      details: { seriesCount },
      disposition: classifyArtifact(Boolean(chart), seriesCount === 2),
      warnings: [
        ...warningsAt("export", exported.warnings),
        ...warningsAt("import", imported.warnings),
      ],
    };
  },
}, {
  boundary: "multi-series SpreadsheetML input keeps only the first Pie series",
  direction: "import",
  family: "Pie",
  expected: {
    details: { firstSeriesName: "First", seriesCount: 1 },
    disposition: "normalized-with-warning",
    warnings: [{
      code: "charts",
      message: PIE_IMPORT_WARNING,
      sheetName: "Charts",
      stage: "import",
    }],
  },
  run: async () => {
    const source = coreChartWorkbook(twoSeriesCoreChart("pie"));
    const imported = await parseFixture(
      await writeOoxmlArchive(encodeXlsxCoreWorkbook(source)),
    );
    const chart = Object.values(imported.state.sheetObjects ?? {})[0]?.chart;
    const seriesCount = chart?.series?.length ?? 0;
    return {
      details: { firstSeriesName: chart?.series?.[0]?.name, seriesCount },
      disposition: classifyArtifact(Boolean(chart), seriesCount === 2),
      warnings: warningsAt("import", imported.warnings),
    };
  },
}, {
  boundary: "numeric category fallback becomes an explicit numeric X range",
  direction: "round-trip",
  family: "Scatter",
  expected: {
    details: { seriesCount: 1, xColumn: 0 },
    disposition: "preserved",
    warnings: [],
  },
  run: async () => {
    const runtime = await rangeChartFixture({
      categories: ["1", "2"],
      series: [{ name: "Y", values: ["10", "20"] }],
      type: "scatter",
    });
    const exported = await exportFixture(runtime);
    const imported = await parseFixture(exported.bytes);
    const chart = Object.values(imported.state.sheetObjects ?? {})[0]?.chart;
    const seriesCount = chart?.series?.length ?? 0;
    const xColumn = chart?.series?.[0]?.xValuesSource?.range.start.col;
    return {
      details: { seriesCount, xColumn },
      disposition: classifyArtifact(Boolean(chart), seriesCount === 1 && xColumn === 0),
      warnings: [
        ...warningsAt("export", exported.warnings),
        ...warningsAt("import", imported.warnings),
      ],
    };
  },
}, {
  boundary: "non-numeric category fallback cannot form XLSX Scatter x-values",
  direction: "export",
  family: "Scatter",
  expected: {
    details: { chartPartPresent: false },
    disposition: "omitted-with-warning",
    warnings: [{
      code: "charts",
      message: SCATTER_FALLBACK_WARNING,
      sheetName: "Sheet1",
      stage: "export",
    }],
  },
  run: async () => {
    const runtime = await rangeChartFixture({
      categories: ["North", "South"],
      series: [{ name: "Y", values: ["10", "20"] }],
      type: "scatter",
    });
    const exported = await exportFixture(runtime);
    const archive = await readOoxmlArchive(exported.bytes);
    const chartPartPresent = archive.parts.has("xl/charts/chart1.xml");
    return {
      details: { chartPartPresent },
      disposition: classifyArtifact(chartPartPresent, chartPartPresent),
      warnings: warningsAt("export", exported.warnings),
    };
  },
}, {
  boundary: "logarithm bases outside Excel's closed 2–1000 interval become 10",
  direction: "round-trip",
  family: "axis",
  expected: {
    details: { logBase: 10 },
    disposition: "normalized-with-warning",
    warnings: [{
      code: "charts",
      message: "A logarithmic chart axis base outside Excel's supported 2–1000 range was normalized from 1.5 to 10.",
      sheetName: "Sheet1",
      stage: "export",
    }],
  },
  run: async () => {
    const runtime = await rangeChartFixture({
      categories: ["A", "B"],
      chart: { axes: { primaryValue: { logarithmic: true, logBase: 1.5 } } },
      series: [{ name: "Value", values: ["1", "10"] }],
      type: "line",
    });
    const exported = await exportFixture(runtime);
    const imported = await parseFixture(exported.bytes);
    const chart = Object.values(imported.state.sheetObjects ?? {})[0]?.chart;
    const logBase = chart?.axes?.primaryValue?.logBase;
    return {
      details: { logBase },
      disposition: classifyArtifact(Boolean(chart), logBase === 1.5),
      warnings: [
        ...warningsAt("export", exported.warnings),
        ...warningsAt("import", imported.warnings),
      ],
    };
  },
}, {
  boundary: "the inclusive logarithm-base limits remain unchanged",
  direction: "round-trip",
  family: "axis",
  expected: {
    details: { logBases: [2, 1_000] },
    disposition: "preserved",
    warnings: [],
  },
  run: async () => {
    const logBases: number[] = [];
    const warnings: WarningSnapshot[] = [];
    for (const original of [2, 1_000]) {
      const runtime = await rangeChartFixture({
        categories: ["A", "B"],
        chart: { axes: { primaryValue: { logarithmic: true, logBase: original } } },
        series: [{ name: "Value", values: ["1", "10"] }],
        type: "line",
      });
      const exported = await exportFixture(runtime);
      const imported = await parseFixture(exported.bytes);
      logBases.push(
        Object.values(imported.state.sheetObjects ?? {})[0]?.chart
          ?.axes?.primaryValue?.logBase ?? Number.NaN,
      );
      warnings.push(
        ...warningsAt("export", exported.warnings),
        ...warningsAt("import", imported.warnings),
      );
    }
    return {
      details: { logBases },
      disposition: classifyArtifact(true, logBases[0] === 2 && logBases[1] === 1_000),
      warnings,
    };
  },
}, {
  boundary: "a semantic column PivotChart binding survives export and import",
  direction: "round-trip",
  family: "PivotChart",
  expected: {
    details: { pivotChart: true, sourceKind: "pivotTableResult", type: "column" },
    disposition: "preserved",
    warnings: [],
  },
  run: async () => {
    const runtime = await pivotChartFixture("column");
    const exported = await exportFixture(runtime);
    const decoded = decodeXlsxCoreWorkbook(await readOoxmlArchive(exported.bytes));
    const imported = await parseFixture(exported.bytes);
    const chart = Object.values(imported.state.sheetObjects ?? {})
      .find((object) => object.kind === "chart")?.chart;
    const details = {
      pivotChart: chart?.pivotChart,
      sourceKind: chart?.source?.kind,
      type: decoded.workbook.sheets[1]?.charts?.[0]?.type,
    };
    return {
      details,
      disposition: classifyArtifact(Boolean(chart), (
        details.pivotChart === true
        && details.sourceKind === "pivotTableResult"
        && details.type === "column"
      )),
      warnings: [
        ...warningsAt("export", exported.warnings),
        ...warningsAt("import", imported.warnings),
      ],
    };
  },
}, {
  boundary: "Excel-incompatible Scatter PivotCharts are not serialized",
  direction: "export",
  family: "PivotChart",
  expected: {
    details: { chartCount: 0 },
    disposition: "omitted-with-warning",
    warnings: [{
      code: "charts",
      message: PIVOT_SCATTER_WARNING,
      sheetName: "Sheet2",
      stage: "export",
    }],
  },
  run: async () => {
    const runtime = await pivotChartFixture("scatter");
    const exported = await exportFixture(runtime);
    const decoded = decodeXlsxCoreWorkbook(await readOoxmlArchive(exported.bytes));
    const chartCount = decoded.workbook.sheets[1]?.charts?.length ?? 0;
    return {
      details: { chartCount },
      disposition: classifyArtifact(chartCount > 0, chartCount > 0),
      warnings: warningsAt("export", exported.warnings),
    };
  },
}];

describe("XLSX chart compatibility matrix", () => {
  afterEach(() => {for (const runtime of runtimes.splice(0)) runtime.dispose();});
  for (const fixture of compatibilityMatrix) {
    it(`${fixture.family} | ${fixture.direction} | ${fixture.expected.disposition} | ${fixture.boundary}`, async () => {
      expect(await fixture.run()).toEqual(fixture.expected);
    });
  }
});
