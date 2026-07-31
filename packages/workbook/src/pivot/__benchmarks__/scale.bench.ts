import { cellKey } from "@msheet/core/cell-address";
import { numberBackend } from "@msheet/core/numeric";
import type { Worksheet } from "@msheet/core/types";
import { bench, describe } from "vitest";
import {
  createPivotComputationJob,
  createPivotRangeSource,
  evaluatePivotComputationBudget,
  PIVOT_COMPUTATION_PERFORMANCE_BUDGET,
  runPivotComputationJob,
  SpreadsheetEngine,
  type ComputePivotResultInput,
  type PivotDefinition,
  type PivotGeneratedRegion,
  type PivotRefreshError,
  type PivotTableResultState,
  type ResolvedPivotSource,
} from "../../index";
import { preflightPivotDependencyCycle } from "../dependency-cycle";

const SHEET_ID = "pivot-benchmark-sheet";
const SOURCE_ID = "pivot-benchmark-source";
const BENCH_OPTIONS = {
  time: 500,
  warmupTime: 100,
};
const EMPTY_RESULT_STATES = new Map<string, PivotTableResultState>();

let sink = 0;

interface PivotScaleFixtureOptions {
  rowCount: number;
  fieldCount: number;
  dimensionCardinality: number;
  measureCount: number;
}

interface PivotScaleFixture {
  engine: SpreadsheetEngine;
  pivotTableId: string;
}

interface PivotNestedAxesFixture extends PivotScaleFixture {
  computationInput: ComputePivotResultInput;
  sourceRowCount: number;
  visibleRowLeafCount: number;
  visibleColumnLeafCount: number;
}

interface PivotDateGroupingFixture extends PivotScaleFixture {
  sourceRowCount: number;
}

interface PivotStructuralEditFixture extends PivotScaleFixture {
  sheetId: string;
  insertRow: number;
  layoutCellCount: number;
}

interface FormulaGraphHarness {
  formulaRecalcPlan: {
    graph: ReadonlyMap<string, ReadonlySet<string>>;
  };
}

interface DependencyPreflightFixture {
  engine: SpreadsheetEngine;
  resolvedSource: ResolvedPivotSource;
}

function createSheet(): Worksheet {
  return {
    id: SHEET_ID,
    name: "Pivot Benchmark",
    cells: {},
    borderEdges: {},
    merges: {},
    columnWidths: {},
    rowHeights: {},
  };
}

function createEngine(
  sheet: Worksheet,
  rows: number,
  cols: number,
): SpreadsheetEngine {
  const engine = new SpreadsheetEngine({
    persistence: null,
    rows,
    cols,
    includeDefaultFormulaFunctionPacks: false,
  });
  engine.replaceDocument({
    sheets: { [SHEET_ID]: sheet },
    sheetOrder: [SHEET_ID],
    config: { rows, cols },
    namedRanges: {},
    tables: {},
  });
  return engine;
}

function setTextCell(
  sheet: Worksheet,
  row: number,
  col: number,
  value: string,
): void {
  sheet.cells[cellKey(row, col)] = { input: value, value };
}

function setNumberCell(
  sheet: Worksheet,
  row: number,
  col: number,
  value: number,
): void {
  sheet.cells[cellKey(row, col)] = {
    input: String(value),
    value: numberBackend.fromNumber(value),
  };
}

function setFormulaCell(
  sheet: Worksheet,
  row: number,
  col: number,
  formula: string,
): void {
  sheet.cells[cellKey(row, col)] = {
    input: formula,
    value: null,
  };
}

function fieldId(index: number): string {
  return `${SOURCE_ID}:field:${index + 1}`;
}

function createPivotScaleFixture(
  options: PivotScaleFixtureOptions,
): PivotScaleFixture {
  const fieldCount = Math.max(options.fieldCount, options.measureCount + 1);
  const sheet = createSheet();
  for (let col = 0; col < fieldCount; col += 1) {
    setTextCell(sheet, 0, col, col === 0 ? "Dimension" : `Value ${col}`);
  }
  for (let row = 1; row <= options.rowCount; row += 1) {
    setTextCell(
      sheet,
      row,
      0,
      `Member ${row % options.dimensionCardinality}`,
    );
    for (let col = 1; col < fieldCount; col += 1) {
      setNumberCell(sheet, row, col, ((row * col) % 997) + 1);
    }
  }

  const outputHeight = options.dimensionCardinality + 3;
  const engine = createEngine(
    sheet,
    options.rowCount + outputHeight + 20,
    fieldCount + options.measureCount + 10,
  );
  const source = createPivotRangeSource({
    id: SOURCE_ID,
    sheetId: SHEET_ID,
    range: {
      start: { row: 0, col: 0 },
      end: { row: options.rowCount, col: fieldCount - 1 },
    },
  });
  if (!engine.addPivotSource(source)) {
    throw new Error("Failed to add PivotTable benchmark source.");
  }

  const definition: PivotDefinition = {
    rowFieldIds: [fieldId(0)],
    columnFieldIds: [],
    filters: [],
    measures: Array.from({ length: options.measureCount }, (_, index) => ({
      id: `measure-${index + 1}`,
      sourceFieldId: fieldId(index + 1),
      caption: `Sum of Value ${index + 1}`,
      summarizeBy: "sum",
    })),
  };
  const created = engine.createPivotTable({
    sourceId: SOURCE_ID,
    sheetId: SHEET_ID,
    anchor: { row: options.rowCount + 5, col: 0 },
    definition,
  });
  if (!created.ok) {
    throw new Error(`Failed to create PivotTable benchmark: ${created.error.message}`);
  }
  return {
    engine,
    pivotTableId: created.pivotTable.id,
  };
}

function createPivotNestedAxesFixture(): PivotNestedAxesFixture {
  const rowParentCount = 12;
  const rowChildCount = 20;
  const columnParentCount = 6;
  const columnChildCount = 4;
  const recordsPerIntersection = 2;
  const sourceRowCount = rowParentCount
    * rowChildCount
    * columnParentCount
    * columnChildCount
    * recordsPerIntersection;
  const sheet = createSheet();
  [
    "Region",
    "Product",
    "Year",
    "Quarter",
    "Sales",
    "Units",
    "Margin",
  ].forEach((header, col) => {
    setTextCell(sheet, 0, col, header);
  });

  let row = 1;
  for (let region = 0; region < rowParentCount; region += 1) {
    for (let product = 0; product < rowChildCount; product += 1) {
      for (let year = 0; year < columnParentCount; year += 1) {
        for (let quarter = 0; quarter < columnChildCount; quarter += 1) {
          for (
            let record = 0;
            record < recordsPerIntersection;
            record += 1
          ) {
            const sales = ((product + 1) * 2)
              + region
              + year
              + quarter
              + record;
            setTextCell(sheet, row, 0, `Region ${region + 1}`);
            setTextCell(sheet, row, 1, `Product ${product + 1}`);
            setTextCell(sheet, row, 2, `FY${year + 1}`);
            setTextCell(sheet, row, 3, `Q${quarter + 1}`);
            setNumberCell(sheet, row, 4, sales);
            setNumberCell(
              sheet,
              row,
              5,
              ((region + product + quarter + record) % 17) + 1,
            );
            setNumberCell(sheet, row, 6, (sales * 3) - product);
            row += 1;
          }
        }
      }
    }
  }
  if (row - 1 !== sourceRowCount) {
    throw new Error(
      `Expected ${sourceRowCount} nested-axis source rows, received ${row - 1}.`,
    );
  }

  const engine = createEngine(sheet, sourceRowCount + 512, 128);
  const source = createPivotRangeSource({
    id: SOURCE_ID,
    sheetId: SHEET_ID,
    range: {
      start: { row: 0, col: 0 },
      end: { row: sourceRowCount, col: 6 },
    },
  });
  if (!engine.addPivotSource(source)) {
    throw new Error("Failed to add nested-axis PivotTable benchmark source.");
  }
  const resolvedSource = engine.resolvePivotSource(source);

  const definition: PivotDefinition = {
    rowFieldIds: [fieldId(0), fieldId(1)],
    columnFieldIds: [fieldId(2), fieldId(3)],
    filters: [{
      id: "product-sales-over-1200",
      kind: "value",
      fieldId: fieldId(1),
      measureId: "sales-sum",
      operator: "greaterThan",
      value: numberBackend.fromNumber(1_200),
    }],
    measures: [
      {
        id: "sales-sum",
        sourceFieldId: fieldId(4),
        caption: "Sum of Sales",
        summarizeBy: "sum",
      },
      {
        id: "units-sum",
        sourceFieldId: fieldId(5),
        caption: "Sum of Units",
        summarizeBy: "sum",
      },
      {
        id: "margin-sum",
        sourceFieldId: fieldId(6),
        caption: "Sum of Margin",
        summarizeBy: "sum",
      },
    ],
    subtotals: [
      { fieldId: fieldId(0), mode: "automatic" },
      { fieldId: fieldId(2), mode: "automatic" },
    ],
  };
  const created = engine.createPivotTable({
    sourceId: SOURCE_ID,
    sheetId: SHEET_ID,
    anchor: { row: sourceRowCount + 5, col: 0 },
    definition,
  });
  if (!created.ok) {
    throw new Error(
      `Failed to create nested-axis PivotTable benchmark: ${created.error.message}`,
    );
  }
  const initialResult = created.resultState.result;
  const collapsedRowMemberId = initialResult?.rowTree[0]?.id;
  const collapsedColumnMemberId = initialResult?.columnTree[0]?.id;
  if (!initialResult || !collapsedRowMemberId || !collapsedColumnMemberId) {
    throw new Error(
      "Expected nested-axis PivotTable benchmark members on both axes.",
    );
  }

  const collapsed = engine.updatePivotTableDefinition(
    created.pivotTable.id,
    {
      ...definition,
      collapsedRowMemberIds: [collapsedRowMemberId],
      collapsedColumnMemberIds: [collapsedColumnMemberId],
    },
  );
  if (!collapsed.ok) {
    throw new Error(
      `Failed to collapse nested-axis PivotTable benchmark groups: ${collapsed.error.message}`,
    );
  }
  const result = collapsed.resultState.result;
  if (!result) {
    throw new Error("Expected an active nested-axis PivotTable benchmark.");
  }
  const visibleRowLeafCount = result.rowTree.reduce(
    (count, member) => count + member.children.length,
    0,
  );
  const visibleColumnLeafCount = result.columnTree.reduce(
    (count, member) => count + member.children.length,
    0,
  );
  if (
    result.rowTree.length !== rowParentCount
    || result.columnTree.length !== columnParentCount
    || visibleRowLeafCount <= rowParentCount
    || visibleRowLeafCount >= rowParentCount * rowChildCount
    || visibleColumnLeafCount
      !== columnParentCount * columnChildCount
    || result.includedRecordCount <= 0
    || result.includedRecordCount >= sourceRowCount
  ) {
    throw new Error(
      "Expected the nested-axis benchmark value filter to retain multi-level members on both axes.",
    );
  }
  const collapsedGroupIntersections = result.groupCells.filter((cell) => (
    cell.role === "subtotal"
    && cell.coordinates.row[cell.coordinates.row.length - 1]?.memberId
      === collapsedRowMemberId
    && cell.coordinates.column[cell.coordinates.column.length - 1]?.memberId
      === collapsedColumnMemberId
  ));
  if (collapsedGroupIntersections.length !== definition.measures.length) {
    throw new Error(
      "Expected the nested-axis benchmark to materialize every measure at the collapsed row-column group intersection.",
    );
  }
  const layout = collapsed.resultState.layout;
  const hasCollapsedRowGroup = layout?.cells.some((cell) => (
    cell.memberExpansionAxis === "row"
    && cell.memberId === collapsedRowMemberId
    && cell.isCollapsed === true
  ));
  const hasCollapsedColumnGroup = layout?.cells.some((cell) => (
    cell.memberExpansionAxis === "column"
    && cell.memberId === collapsedColumnMemberId
    && cell.isCollapsed === true
  ));
  if (!hasCollapsedRowGroup || !hasCollapsedColumnGroup) {
    throw new Error(
      "Expected the nested-axis benchmark layout to retain collapsed groups on both axes.",
    );
  }

  return {
    computationInput: {
      fields: resolvedSource.fields,
      records: resolvedSource.records,
      definition: collapsed.pivotTable.definition,
      numericBackend: numberBackend,
    },
    engine,
    pivotTableId: collapsed.pivotTable.id,
    sourceRowCount,
    visibleRowLeafCount,
    visibleColumnLeafCount,
  };
}

function createPivotDateGroupingFixture(): PivotDateGroupingFixture {
  const sourceRowCount = 11_520;
  const sheet = createSheet();
  setTextCell(sheet, 0, 0, "Date");
  setTextCell(sheet, 0, 1, "Sales");
  for (let row = 1; row <= sourceRowCount; row += 1) {
    sheet.cells[cellKey(row, 0)] = {
      input: String(44_000 + (row % 1_460)),
      value: numberBackend.fromNumber(44_000 + (row % 1_460)),
      format: { displayFormat: "yyyy-mm-dd" },
    };
    setNumberCell(sheet, row, 1, (row % 997) + 1);
  }
  const engine = createEngine(sheet, sourceRowCount + 128, 16);
  const source = createPivotRangeSource({
    id: SOURCE_ID,
    sheetId: SHEET_ID,
    range: {
      start: { row: 0, col: 0 },
      end: { row: sourceRowCount, col: 1 },
    },
  });
  if (!engine.addPivotSource(source)) {
    throw new Error("Failed to add date-grouping PivotTable benchmark source.");
  }
  const definition: PivotDefinition = {
    rowFieldIds: [fieldId(0)],
    columnFieldIds: [],
    filters: [],
    measures: [{
      id: "sales-sum",
      sourceFieldId: fieldId(1),
      caption: "Sum of Sales",
      summarizeBy: "sum",
    }],
    dateGroupings: [{
      fieldId: fieldId(0),
      levels: ["year", "quarter", "month"],
    }],
  };
  const created = engine.createPivotTable({
    sourceId: SOURCE_ID,
    sheetId: SHEET_ID,
    anchor: { row: sourceRowCount + 5, col: 0 },
    definition,
  });
  if (!created.ok) {
    throw new Error(
      `Failed to create date-grouping benchmark: ${created.error.message}`,
    );
  }
  return {
    engine,
    pivotTableId: created.pivotTable.id,
    sourceRowCount,
  };
}

function createPivotStructuralEditFixture(): PivotStructuralEditFixture {
  const fixture = createPivotScaleFixture({
    rowCount: 2_000,
    fieldCount: 20,
    dimensionCardinality: 2_000,
    measureCount: 19,
  });
  const resultState = fixture.engine.getPivotTableResultState(
    fixture.pivotTableId,
  );
  if (!resultState?.layout || !resultState.region) {
    throw new Error("Expected an active PivotTable structural-edit fixture.");
  }
  const layoutCellCount = resultState.layout.cells.length;
  if (layoutCellCount !== 40_040) {
    throw new Error(
      `Expected 40,040 layout cells, received ${layoutCellCount}.`,
    );
  }
  return {
    ...fixture,
    sheetId: SHEET_ID,
    insertRow: resultState.region.anchor.row,
    layoutCellCount,
  };
}

function createResolvedSource(
  engine: SpreadsheetEngine,
  rowCount: number,
  colCount: number,
): ResolvedPivotSource {
  return engine.resolvePivotSource(createPivotRangeSource({
    id: SOURCE_ID,
    sheetId: SHEET_ID,
    range: {
      start: { row: 0, col: 0 },
      end: { row: rowCount, col: colCount - 1 },
    },
  }));
}

function createGeneratedRegion(
  height: number,
  width: number,
  anchor: { row: number; col: number } = { row: 10, col: 10 },
): PivotGeneratedRegion {
  return {
    sheetId: SHEET_ID,
    anchor,
    range: {
      start: { ...anchor },
      end: {
        row: anchor.row + height - 1,
        col: anchor.col + width - 1,
      },
    },
    height,
    width,
  };
}

function runDependencyPreflight(
  fixture: DependencyPreflightFixture,
  region: PivotGeneratedRegion,
): PivotRefreshError | null {
  // This is deliberately an internal microbenchmark. Keep the production API closed.
  const harness = fixture.engine as unknown as FormulaGraphHarness;
  return preflightPivotDependencyCycle({
    resolvedSource: fixture.resolvedSource,
    regions: [region],
    context: { sourceId: SOURCE_ID },
    resultStates: EMPTY_RESULT_STATES,
    formulaGraph: harness.formulaRecalcPlan.graph,
  });
}

function verifyDependencyPreflightFixture(
  fixture: DependencyPreflightFixture,
  region: PivotGeneratedRegion,
  expectsCycle: boolean,
): void {
  const error = runDependencyPreflight(fixture, region);
  if ((error?.code === "dependencyCycle") !== expectsCycle) {
    throw new Error(
      expectsCycle
        ? "Expected dependency-cycle benchmark fixture to detect a cycle."
        : "Expected dependency-cycle benchmark fixture to remain acyclic.",
    );
  }
}

function createGeneratedAreaFixture(): DependencyPreflightFixture {
  const sheet = createSheet();
  setTextCell(sheet, 0, 0, "Dimension");
  setTextCell(sheet, 1, 0, "Member");
  const engine = createEngine(sheet, 1_200, 120);
  return {
    engine,
    resolvedSource: createResolvedSource(engine, 1, 1),
  };
}

function createFormulaVolumeFixture(
  formulaCount: number,
): DependencyPreflightFixture {
  const sheet = createSheet();
  setTextCell(sheet, 0, 0, "Value");
  setNumberCell(sheet, 0, 9, 1);
  for (let row = 1; row <= formulaCount; row += 1) {
    setFormulaCell(sheet, row, 0, `=J1+${row}`);
  }
  const engine = createEngine(sheet, formulaCount + 20, 12);
  return {
    engine,
    resolvedSource: createResolvedSource(engine, formulaCount, 1),
  };
}

function createDependencyDepthFixture(
  dependencyDepth: number,
): DependencyPreflightFixture {
  const sheet = createSheet();
  setTextCell(sheet, 0, 0, "Value");
  setFormulaCell(sheet, 1, 0, "=B1");
  for (let row = 0; row < dependencyDepth; row += 1) {
    setFormulaCell(
      sheet,
      row,
      1,
      row === dependencyDepth - 1 ? "=D1" : `=B${row + 2}`,
    );
  }
  const engine = createEngine(sheet, dependencyDepth + 10, 6);
  return {
    engine,
    resolvedSource: createResolvedSource(engine, 1, 1),
  };
}

const pivotScaleFixtures = {
  baseline: createPivotScaleFixture({
    rowCount: 1_000,
    fieldCount: 4,
    dimensionCardinality: 10,
    measureCount: 1,
  }),
  tall: createPivotScaleFixture({
    rowCount: 10_000,
    fieldCount: 4,
    dimensionCardinality: 10,
    measureCount: 1,
  }),
  wide: createPivotScaleFixture({
    rowCount: 1_000,
    fieldCount: 32,
    dimensionCardinality: 10,
    measureCount: 1,
  }),
  highCardinality: createPivotScaleFixture({
    rowCount: 5_000,
    fieldCount: 4,
    dimensionCardinality: 1_000,
    measureCount: 1,
  }),
  multipleMeasures: createPivotScaleFixture({
    rowCount: 5_000,
    fieldCount: 12,
    dimensionCardinality: 100,
    measureCount: 8,
  }),
  nestedAxes: createPivotNestedAxesFixture(),
  dateGrouping: createPivotDateGroupingFixture(),
};
const pivotStructuralEditFixture = createPivotStructuralEditFixture();

const generatedAreaFixture = createGeneratedAreaFixture();
const formulaVolumeFixtures = {
  oneThousand: createFormulaVolumeFixture(1_000),
  tenThousand: createFormulaVolumeFixture(10_000),
};
const dependencyDepthFixtures = {
  oneHundred: createDependencyDepthFixture(100),
  oneThousand: createDependencyDepthFixture(1_000),
};
const generatedRegions = {
  tenThousand: createGeneratedRegion(100, 100),
  oneHundredThousand: createGeneratedRegion(1_000, 100),
  formulaScan: createGeneratedRegion(2, 2),
  dependencyCycle: createGeneratedRegion(2, 2, { row: 0, col: 3 }),
};

verifyDependencyPreflightFixture(
  generatedAreaFixture,
  generatedRegions.oneHundredThousand,
  false,
);
verifyDependencyPreflightFixture(
  formulaVolumeFixtures.tenThousand,
  generatedRegions.formulaScan,
  false,
);
verifyDependencyPreflightFixture(
  dependencyDepthFixtures.oneThousand,
  generatedRegions.dependencyCycle,
  true,
);

function benchmarkRefresh(
  name: string,
  fixture: PivotScaleFixture,
): void {
  bench(name, () => {
    const refreshed = fixture.engine.refreshPivotTable(fixture.pivotTableId);
    if (!refreshed.ok) {
      throw new Error(`PivotTable benchmark refresh failed: ${refreshed.error.message}`);
    }
    sink += refreshed.pivotTable.resultRevision;
  }, BENCH_OPTIONS);
}

describe("PivotTable refresh scale", () => {
  benchmarkRefresh("1k rows x 4 fields baseline", pivotScaleFixtures.baseline);
  benchmarkRefresh("10k rows x 4 fields tall source", pivotScaleFixtures.tall);
  benchmarkRefresh("1k rows x 32 fields wide source", pivotScaleFixtures.wide);
  benchmarkRefresh(
    "5k rows x 1k-member dimension",
    pivotScaleFixtures.highCardinality,
  );
  benchmarkRefresh(
    "5k rows x 8 measures",
    pivotScaleFixtures.multipleMeasures,
  );
  benchmarkRefresh(
    [
      `${pivotScaleFixtures.nestedAxes.sourceRowCount.toLocaleString("en-US")} rows`,
      `${pivotScaleFixtures.nestedAxes.visibleRowLeafCount} filtered row leaves`,
      `${pivotScaleFixtures.nestedAxes.visibleColumnLeafCount} column leaves`,
      "2-level axes x 3 measures with collapsed groups",
    ].join(", "),
    pivotScaleFixtures.nestedAxes,
  );
  benchmarkRefresh(
    "11,520 rows with Year > Quarter > Month grouping",
    pivotScaleFixtures.dateGrouping,
  );
});

describe("PivotTable computation-job budget", () => {
  const fixture = pivotScaleFixtures.nestedAxes;
  const totalBudgetMs =
    PIVOT_COMPUTATION_PERFORMANCE_BUDGET.nestedAxesTotalDurationMs;

  bench(
    [
      `${fixture.sourceRowCount.toLocaleString("en-US")} rows`,
      "base aggregation + value-calculation job",
      `total budget <= ${totalBudgetMs} ms`,
    ].join(", "),
    () => {
      const job = createPivotComputationJob(fixture.computationInput);
      const result = runPivotComputationJob(job);
      const evaluation = evaluatePivotComputationBudget(
        job.getSnapshot().metrics,
        totalBudgetMs,
      );
      if (evaluation.totalOverBudget) {
        throw new Error(
          `Pivot computation-job budget exceeded ${totalBudgetMs} ms.`,
        );
      }
      sink += result.cells.length;
    },
    BENCH_OPTIONS,
  );

  const dateFixture = pivotScaleFixtures.dateGrouping;
  const dateGroupingBudget =
    PIVOT_COMPUTATION_PERFORMANCE_BUDGET.dateGroupingRefreshTotalDurationMs;
  const dateGroupingDispatchBudget =
    PIVOT_COMPUTATION_PERFORMANCE_BUDGET.dateGroupingHostDispatchDurationMs;
  bench(
    [
      `${dateFixture.sourceRowCount.toLocaleString("en-US")} rows`,
      "raw date-grouping source dispatch",
      `host budget <= ${dateGroupingDispatchBudget} ms`,
    ].join(", "),
    () => {
      const startedAt = performance.now();
      const task = dateFixture.engine.refreshPivotTableAsync(
        dateFixture.pivotTableId,
      );
      const durationMs = performance.now() - startedAt;
      task.cancel();
      if (durationMs > dateGroupingDispatchBudget) {
        throw new Error(
          `Date-grouping host dispatch budget exceeded ${dateGroupingDispatchBudget} ms.`,
        );
      }
      sink += durationMs;
    },
    BENCH_OPTIONS,
  );
  bench(
    [
      `${dateFixture.sourceRowCount.toLocaleString("en-US")} rows`,
      "date grouping from raw records",
      `end-to-end refresh budget <= ${dateGroupingBudget} ms`,
    ].join(", "),
    () => {
      const startedAt = performance.now();
      const refreshed = dateFixture.engine.refreshPivotTable(
        dateFixture.pivotTableId,
      );
      const durationMs = performance.now() - startedAt;
      if (!refreshed.ok) {
        throw new Error(
          `Date-grouping refresh failed: ${refreshed.error.message}`,
        );
      }
      if (durationMs > dateGroupingBudget) {
        throw new Error(
          `Date-grouping refresh budget exceeded ${dateGroupingBudget} ms.`,
        );
      }
      sink += refreshed.resultState.result?.cells.length ?? 0;
    },
    BENCH_OPTIONS,
  );
});

describe("PivotTable structural-edit scale", () => {
  const fixture = pivotStructuralEditFixture;

  bench(
    `insert one row at a ${fixture.layoutCellCount.toLocaleString("en-US")}-cell generated-region boundary`,
    () => {
      if (!fixture.engine.insertRows(fixture.sheetId, fixture.insertRow)) {
        throw new Error("PivotTable structural-edit benchmark insert failed.");
      }
      queueMicrotask(() => {
        // Tinybench yields between synchronous samples, keeping restoration untimed.
        // Vitest does not forward Tinybench's per-task iteration hooks.
        if (!fixture.engine.deleteRows(fixture.sheetId, fixture.insertRow)) {
          throw new Error(
            "Failed to restore the PivotTable structural-edit benchmark fixture.",
          );
        }
      });
    },
    BENCH_OPTIONS,
  );
});

describe("PivotTable dependency-cycle preflight scale", () => {
  bench("materialize 10k generated cells", () => {
    sink += runDependencyPreflight(
      generatedAreaFixture,
      generatedRegions.tenThousand,
    ) ? 1 : 0;
  }, BENCH_OPTIONS);

  bench("materialize 100k generated cells", () => {
    sink += runDependencyPreflight(
      generatedAreaFixture,
      generatedRegions.oneHundredThousand,
    ) ? 1 : 0;
  }, BENCH_OPTIONS);

  bench("scan 1k source formulas without a cycle", () => {
    sink += runDependencyPreflight(
      formulaVolumeFixtures.oneThousand,
      generatedRegions.formulaScan,
    ) ? 1 : 0;
  }, BENCH_OPTIONS);

  bench("scan 10k source formulas without a cycle", () => {
    sink += runDependencyPreflight(
      formulaVolumeFixtures.tenThousand,
      generatedRegions.formulaScan,
    ) ? 1 : 0;
  }, BENCH_OPTIONS);

  bench("detect a cycle through 100 formula dependencies", () => {
    sink += runDependencyPreflight(
      dependencyDepthFixtures.oneHundred,
      generatedRegions.dependencyCycle,
    ) ? 1 : 0;
  }, BENCH_OPTIONS);

  bench("detect a cycle through 1k formula dependencies", () => {
    sink += runDependencyPreflight(
      dependencyDepthFixtures.oneThousand,
      generatedRegions.dependencyCycle,
    ) ? 1 : 0;
  }, BENCH_OPTIONS);
});
