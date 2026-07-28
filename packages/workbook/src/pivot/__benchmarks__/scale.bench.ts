import { cellKey } from "@msheet/core/cell-address";
import { numberBackend } from "@msheet/core/numeric";
import type { Worksheet } from "@msheet/core/types";
import { bench, describe } from "vitest";
import {
  createPivotRangeSource,
  SpreadsheetEngine,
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
