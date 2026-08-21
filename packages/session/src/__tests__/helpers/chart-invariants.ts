import { createChartRenderViewModel } from "@msheet/charts";
import type {
  ChartRangeReference,
  ChartType,
} from "@msheet/core/types";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../../SpreadsheetSession";

export const SERIES_IDENTITY_CHART_TYPES = [
  "column",
  "bar",
  "line",
  "area",
  "scatter",
  "doughnut",
] as const satisfies readonly ChartType[];

export const CIRCULAR_CHART_TYPES = [
  "pie",
  "doughnut",
] as const satisfies readonly ChartType[];

export const REVERSIBLE_PIE_SOURCE_TYPES = [
  "column",
  "bar",
  "line",
  "area",
  "scatter",
  "doughnut",
] as const satisfies readonly ChartType[];

export interface ChartInvariantScenario {
  engine: SpreadsheetEngine;
  objectId: string;
  render: () => ReturnType<typeof createChartRenderViewModel>;
  session: SpreadsheetSession;
  sheetId: string;
}

export function createSeriesIdentityScenario(
  type: typeof SERIES_IDENTITY_CHART_TYPES[number],
): ChartInvariantScenario {
  const { engine, session, sheetId } = createEmptyScenario();
  setRows(engine, sheetId, [
    ["Category", "Hidden", "Visible", "X"],
    ["A", "10", "100", "1"],
    ["B", "20", "200", "2"],
    ["C", "30", "300", "3"],
  ]);
  const xValuesSource = range(sheetId, 1, 3, 3, 3);
  const object = engine.createChartSheetObject(sheetId, {
    anchor: { cell: { row: 0, col: 6 } },
    chart: {
      dataOptions: { includeHiddenColumns: false },
      series: [{
        color: "#aa0000",
        name: "Hidden",
        sourceIndex: 0,
        style: { line: { color: "#bb0000", width: 2 } },
        ...(type === "scatter" ? { xValuesSource } : {}),
      }, {
        color: "#0000aa",
        name: "Visible",
        sourceIndex: 1,
        style: { line: { color: "#0000bb", width: 4 } },
        ...(type === "scatter" ? { xValuesSource } : {}),
      }],
      source: {
        kind: "range",
        orientation: "columns",
        range: { start: { row: 0, col: 0 }, end: { row: 3, col: 2 } },
        sheetId,
      },
      type,
    },
  });
  if (!object) throw new Error(`Expected ${type} chart object`);
  session.sheetObjects.selectObject(object.id);
  return finalizeScenario(engine, session, sheetId, object.id);
}

export function createCircularCategoryScenario(
  type: typeof CIRCULAR_CHART_TYPES[number],
): ChartInvariantScenario {
  const { engine, session, sheetId } = createEmptyScenario();
  setRows(engine, sheetId, [
    ["Category", "Sales"],
    ["A", "10"],
    ["B", "20"],
    ["C", "30"],
  ]);
  const object = engine.createChartSheetObject(sheetId, {
    anchor: { cell: { row: 0, col: 4 } },
    chart: {
      categoryStyles: [
        { color: "#aa0000" },
        { color: "#00aa00" },
        { color: "#0000aa" },
      ],
      dataOptions: {
        includeFilteredRows: false,
        includeHiddenRows: false,
      },
      series: [{ name: "Sales", sourceIndex: 0 }],
      source: {
        kind: "range",
        orientation: "columns",
        range: { start: { row: 0, col: 0 }, end: { row: 3, col: 1 } },
        sheetId,
      },
      type,
    },
  });
  if (!object) throw new Error(`Expected ${type} chart object`);
  session.sheetObjects.selectObject(object.id);
  return finalizeScenario(engine, session, sheetId, object.id);
}

export function createIndependentPointProjectionScenario(): ChartInvariantScenario {
  const { engine, session, sheetId } = createEmptyScenario(24, 12);
  setCells(engine, sheetId, [
    [0, 0, "A"], [1, 0, "B"], [2, 0, "C"],
    [4, 1, "1"], [5, 1, "2"], [6, 1, "3"],
    [8, 2, "10"], [9, 2, "20"], [10, 2, "30"],
    [12, 3, "100"], [13, 3, "200"], [14, 3, "300"],
    [4, 5, "11"], [4, 6, "12"], [4, 7, "13"],
    [8, 5, "110"], [8, 6, "120"], [8, 7, "130"],
    [12, 5, "1000"], [12, 6, "1200"], [12, 7, "1300"],
  ]);
  const explicitSeries = (
    name: string,
    xCol: number,
    yCol: number,
    sizeCol: number,
  ) => ({
    bubbleSizeSource: range(sheetId, 12, sizeCol, 14, sizeCol),
    name,
    valuesSource: range(sheetId, 8, yCol, 10, yCol),
    xValuesSource: range(sheetId, 4, xCol, 6, xCol),
  });
  const object = engine.createChartSheetObject(sheetId, {
    anchor: { cell: { row: 0, col: 9 } },
    chart: {
      categorySource: range(sheetId, 0, 0, 2, 0),
      dataOptions: { includeHiddenRows: false },
      series: [
        explicitSeries("Projected", 1, 2, 3),
        {
          bubbleSizeSource: range(sheetId, 12, 5, 12, 7),
          name: "Complete",
          valuesSource: range(sheetId, 8, 5, 8, 7),
          xValuesSource: range(sheetId, 4, 5, 4, 7),
        },
      ],
      source: {
        kind: "range",
        orientation: "columns",
        range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
        sheetId,
      },
      type: "bubble",
    },
  });
  if (!object) throw new Error("Expected Bubble chart object");
  session.sheetObjects.selectObject(object.id);
  return finalizeScenario(engine, session, sheetId, object.id);
}

export function createImplicitBubblePieScenario(): ChartInvariantScenario {
  const { engine, session, sheetId } = createEmptyScenario();
  setRows(engine, sheetId, [
    ["Label", "X", "Y", "Size"],
    ["A", "1", "10", "100"],
    ["B", "2", "20", "200"],
  ]);
  const object = engine.createChartSheetObject(sheetId, {
    anchor: { cell: { row: 0, col: 6 } },
    chart: {
      series: [{ sourceIndex: 0 }, {
        color: "#123456",
        name: "Authored Y",
        sourceIndex: 1,
        style: {
          fill: { color: "#234567" },
          line: { color: "#345678", width: 3 },
          marker: { shape: "diamond", size: 9 },
        },
      }, { sourceIndex: 2 }],
      source: {
        kind: "range",
        orientation: "columns",
        range: { start: { row: 0, col: 0 }, end: { row: 2, col: 3 } },
        sheetId,
      },
      type: "bubble",
    },
  });
  if (!object) throw new Error("Expected implicit Bubble chart object");
  session.sheetObjects.selectObject(object.id);
  return finalizeScenario(engine, session, sheetId, object.id);
}

export function createExplicitBubblePieScenario(): ChartInvariantScenario {
  const { engine, session, sheetId } = createEmptyScenario();
  setRows(engine, sheetId, [
    ["Category"],
    ["A"],
    ["B"],
  ]);
  const roleSheetId = engine.addSheet();
  setRows(engine, roleSheetId, [
    ["X", "Y", "Size"],
    ["1", "10", "100"],
    ["2", "20", "200"],
  ]);
  const object = engine.createChartSheetObject(sheetId, {
    anchor: { cell: { row: 0, col: 6 } },
    chart: {
      categorySource: range(sheetId, 1, 0, 2, 0),
      series: [{
        bubbleSizeSource: range(roleSheetId, 1, 2, 2, 2),
        color: "#abcdef",
        name: "Explicit",
        valuesSource: range(roleSheetId, 1, 1, 2, 1),
        xValuesSource: range(roleSheetId, 1, 0, 2, 0),
      }],
      type: "bubble",
    },
  });
  if (!object) throw new Error("Expected explicit Bubble chart object");
  session.sheetObjects.selectObject(object.id);
  return finalizeScenario(engine, session, sheetId, object.id);
}

export function range(
  sheetId: string,
  startRow: number,
  startCol: number,
  endRow: number,
  endCol: number,
): ChartRangeReference {
  return {
    range: {
      start: { row: startRow, col: startCol },
      end: { row: endRow, col: endCol },
    },
    sheetId,
  };
}

function createEmptyScenario(rows = 12, cols = 10) {
  const engine = new SpreadsheetEngine({ cols, persistence: null, rows });
  const session = new SpreadsheetSession(engine);
  return {
    engine,
    session,
    sheetId: session.getState().activeSheetId,
  };
}

function finalizeScenario(
  engine: SpreadsheetEngine,
  session: SpreadsheetSession,
  sheetId: string,
  objectId: string,
): ChartInvariantScenario {
  return {
    engine,
    objectId,
    render: () => {
      const object = engine.getSheetObject(objectId);
      return createChartRenderViewModel({
        chart: object?.kind === "chart" ? object.chart : undefined,
        data: engine.getResolvedChartData(objectId),
        fallbackTitle: "Invariant chart",
      });
    },
    session,
    sheetId,
  };
}

function setRows(
  engine: SpreadsheetEngine,
  sheetId: string,
  rows: readonly (readonly string[])[],
): void {
  rows.forEach((row, rowIndex) => row.forEach((input, colIndex) => {
    engine.setCellInput(sheetId, rowIndex, colIndex, input);
  }));
}

function setCells(
  engine: SpreadsheetEngine,
  sheetId: string,
  cells: ReadonlyArray<readonly [row: number, col: number, input: string]>,
): void {
  for (const [row, col, input] of cells) {
    engine.setCellInput(sheetId, row, col, input);
  }
}
