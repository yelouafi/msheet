import type { SheetObject } from "@msheet/core/types";
import {
  createPivotRangeSource,
} from "@msheet/pivot";
import {
  SpreadsheetEngine,
  type WorkbookDocument,
} from "@msheet/workbook";
import {
  type PivotDefinition,
} from "@msheet/core/pivot-definition";
import { SpreadsheetSession } from "../../SpreadsheetSession";

const SOURCE_ROWS = 50;
const SOURCE_COLS = 36;

export interface ObjectStructuralIntegrityFixture {
  archiveSheetId: string;
  chartId: string;
  engine: SpreadsheetEngine;
  pivotChartId: string;
  pivotSourceId: string;
  pivotTableId: string;
  reportSheetId: string;
  session: SpreadsheetSession;
  slicerId: string;
  sourceSheetId: string;
  tableId: string;
}

function setMatrix(
  engine: SpreadsheetEngine,
  sheetId: string,
  startRow: number,
  startCol: number,
  values: readonly (readonly string[])[],
): void {
  values.forEach((row, rowOffset) => {
    row.forEach((value, colOffset) => {
      engine.setCellInput(
        sheetId,
        startRow + rowOffset,
        startCol + colOffset,
        value,
      );
    });
  });
}

function requireObject(
  object: SheetObject | null,
  description: string,
): SheetObject {
  if (!object) throw new Error(`Expected ${description} creation to succeed.`);
  return object;
}

export function createObjectStructuralIntegrityFixture(
  prepareDocument?: (
    document: WorkbookDocument,
    ids: { tableId: string },
  ) => void,
): ObjectStructuralIntegrityFixture {
  let engine = new SpreadsheetEngine({
    cols: SOURCE_COLS,
    persistence: null,
    rows: SOURCE_ROWS,
  });
  const sourceSheetId = engine.getState().sheetOrder[0]!;
  const reportSheetId = engine.addSheet();
  const archiveSheetId = engine.addSheet();
  engine.renameSheet(sourceSheetId, "Source");
  engine.renameSheet(reportSheetId, "Report");
  engine.renameSheet(archiveSheetId, "Archive");

  setMatrix(engine, sourceSheetId, 2, 2, [
    ["Region", "Product", "Sales"],
    ["East", "Apples", "10"],
    ["West", "Pears", "20"],
    ["East", "Pears", "30"],
  ]);
  const table = engine.createTable({
    end: { row: 5, col: 4 },
    hasHeaders: true,
    name: "SalesTable",
    sheetId: sourceSheetId,
    start: { row: 2, col: 2 },
  });
  if (!table) throw new Error("Expected table creation to succeed.");
  if (!engine.applyFilterTarget(
    { kind: "table", sheetId: sourceSheetId, tableId: table.id },
    {
      topLeft: { row: 2, col: 2 },
      bottomRight: { row: 5, col: 4 },
    },
    { 2: { type: "equals", value: "East" } },
  )) {
    throw new Error("Expected table filter creation to succeed.");
  }

  setMatrix(engine, sourceSheetId, 8, 6, [
    ["Status", "Amount"],
    ["Open", "10"],
    ["Closed", "20"],
    ["Open", "30"],
  ]);
  if (!engine.applyRangeFilter(
    sourceSheetId,
    {
      topLeft: { row: 8, col: 6 },
      bottomRight: { row: 11, col: 7 },
    },
    { 6: { type: "equals", value: "Open" } },
  )) {
    throw new Error("Expected range filter creation to succeed.");
  }

  setMatrix(engine, sourceSheetId, 14, 9, [
    ["Region", "Product", "Sales"],
    ["East", "Apples", "10"],
    ["East", "Pears", "20"],
    ["West", "Apples", "5"],
  ]);
  const pivotSourceId = "structural-pivot-source";
  const pivotSource = engine.addPivotSource(createPivotRangeSource({
    id: pivotSourceId,
    range: {
      start: { row: 14, col: 9 },
      end: { row: 17, col: 11 },
    },
    sheetId: sourceSheetId,
  }));
  if (!pivotSource) throw new Error("Expected Pivot source creation to succeed.");
  const definition: PivotDefinition = {
    columnFieldIds: [`${pivotSourceId}:field:2`],
    filters: [],
    measures: [{
      caption: "Sum of Sales",
      id: "structural-sales-sum",
      sourceFieldId: `${pivotSourceId}:field:3`,
      summarizeBy: "sum",
    }],
    rowFieldIds: [`${pivotSourceId}:field:1`],
  };
  const pivotResult = engine.createPivotTable({
    anchor: { row: 8, col: 2 },
    definition,
    sheetId: reportSheetId,
    sourceId: pivotSourceId,
  });
  if (!pivotResult.ok) throw new Error("Expected PivotTable creation to succeed.");

  setMatrix(engine, sourceSheetId, 20, 13, [
    ["Quarter", "Revenue", "Margin"],
    ["Q1", "100", "40"],
    ["Q2", "120", "45"],
    ["Q3", "140", "50"],
  ]);
  setMatrix(engine, sourceSheetId, 20, 17, [
    ["Forecast"],
    ["110"],
    ["130"],
    ["150"],
  ]);
  const chart = requireObject(engine.createChartSheetObject(reportSheetId, {
    anchor: { cell: { row: 8, col: 15 }, height: 260, width: 420 },
    chart: {
      axes: {
        primaryValue: {
          title: {
            source: { cell: { row: 20, col: 15 }, sheetId: sourceSheetId },
          },
        },
      },
      categorySource: {
        range: { start: { row: 21, col: 13 }, end: { row: 23, col: 13 } },
        sheetId: sourceSheetId,
      },
      series: [{
        color: "#3366cc",
        name: "Revenue",
        sourceIndex: 0,
      }, {
        color: "#dc3912",
        name: "Margin",
        sourceIndex: 1,
      }, {
        color: "#109618",
        nameSource: { cell: { row: 20, col: 17 }, sheetId: sourceSheetId },
        valuesSource: {
          range: { start: { row: 21, col: 17 }, end: { row: 23, col: 17 } },
          sheetId: sourceSheetId,
        },
      }],
      source: {
        kind: "range",
        orientation: "columns",
        range: { start: { row: 20, col: 13 }, end: { row: 23, col: 15 } },
        sheetId: sourceSheetId,
      },
      titleOptions: {
        source: { cell: { row: 20, col: 13 }, sheetId: sourceSheetId },
      },
      type: "line",
    },
    name: "Structural chart",
  }), "chart");
  const pivotChart = requireObject(engine.createPivotChartSheetObject(
    reportSheetId,
    {
      anchor: { cell: { row: 16, col: 15 }, height: 260, width: 420 },
      name: "Structural PivotChart",
      pivotTableId: pivotResult.pivotTable.id,
      type: "column",
    },
  ), "PivotChart");
  const slicer = requireObject(engine.createPivotSlicerSheetObject(
    reportSheetId,
    {
      anchor: { cell: { row: 24, col: 15 }, height: 260, width: 220 },
      fieldId: `${pivotSourceId}:field:1`,
      name: "Structural slicer",
      pivotTableId: pivotResult.pivotTable.id,
    },
  ), "slicer");

  if (engine.getResolvedChartData(chart.id)?.series.length !== 3) {
    throw new Error("Expected three resolved regular-chart series.");
  }
  if ((engine.getResolvedChartData(pivotChart.id)?.series.length ?? 0) < 1) {
    throw new Error("Expected resolved PivotChart series.");
  }

  if (prepareDocument) {
    const document = engine.createWorkbookDocument();
    prepareDocument(document, { tableId: table.id });
    engine = SpreadsheetEngine.fromDocument(document, {
      cols: SOURCE_COLS,
      persistence: null,
      rows: SOURCE_ROWS,
    });
  }
  const session = new SpreadsheetSession(engine);
  return {
    archiveSheetId,
    chartId: chart.id,
    engine,
    pivotChartId: pivotChart.id,
    pivotSourceId,
    pivotTableId: pivotResult.pivotTable.id,
    reportSheetId,
    session,
    slicerId: slicer.id,
    sourceSheetId,
    tableId: table.id,
  };
}

export function takeObjectStructuralIntegritySnapshot(
  fixture: ObjectStructuralIntegrityFixture,
) {
  const {
    archiveSheetId,
    chartId,
    engine,
    pivotChartId,
    pivotSourceId,
    pivotTableId,
    reportSheetId,
    slicerId,
    sourceSheetId,
    tableId,
  } = fixture;
  const table = engine.getTable(tableId);
  const pivotSource = engine.getPivotSource(pivotSourceId);
  const pivotTable = engine.getPivotTable(pivotTableId);
  const document = engine.createDocumentSnapshot();
  if (!table || !pivotSource || !pivotTable || pivotSource.kind !== "range") {
    throw new Error("Expected structural integrity fixture objects to exist.");
  }
  return structuredClone({
    chart: engine.getSheetObject(chartId),
    chartData: engine.getResolvedChartData(chartId),
    filteredRows: document.sheets[sourceSheetId]?.filteredRows ?? {},
    pivotChart: engine.getSheetObject(pivotChartId),
    pivotChartData: engine.getResolvedChartData(pivotChartId),
    pivotSource: {
      fieldIds: [...pivotSource.fieldIds],
      id: pivotSource.id,
      kind: pivotSource.kind,
      range: pivotSource.range,
      sheetId: pivotSource.sheetId,
    },
    pivotTable: {
      anchor: pivotTable.anchor,
      definition: pivotTable.definition,
      id: pivotTable.id,
      name: pivotTable.name,
      sheetId: pivotTable.sheetId,
      sourceId: pivotTable.sourceId,
    },
    sheetNames: {
      archive: document.sheets[archiveSheetId]?.name,
      report: document.sheets[reportSheetId]?.name,
      source: document.sheets[sourceSheetId]?.name,
    },
    sheetOrder: document.sheetOrder,
    slicer: engine.getSheetObject(slicerId),
    table,
    worksheetFilter: document.sheets[sourceSheetId]?.filters,
  });
}

export function takeObjectStructuralDurableIdentity(
  fixture: ObjectStructuralIntegrityFixture,
) {
  const snapshot = takeObjectStructuralIntegritySnapshot(fixture);
  const chart = snapshot.chart;
  const pivotChart = snapshot.pivotChart;
  const slicer = snapshot.slicer;
  if (!chart || chart.kind !== "chart") throw new Error("Expected chart object.");
  if (!pivotChart || pivotChart.kind !== "chart") throw new Error("Expected PivotChart object.");
  if (!slicer || slicer.kind !== "slicer") throw new Error("Expected slicer object.");
  return {
    chart: {
      id: chart.id,
      name: chart.name,
      sheetId: chart.sheetId,
      series: chart.chart?.series?.map((series) => ({
        color: series.color,
        sourceIndex: series.sourceIndex,
      })),
    },
    pivotChart: {
      id: pivotChart.id,
      name: pivotChart.name,
      pivotChart: pivotChart.chart?.pivotChart,
      sheetId: pivotChart.sheetId,
      source: pivotChart.chart?.source,
    },
    pivotSource: {
      fieldIds: snapshot.pivotSource.fieldIds,
      id: snapshot.pivotSource.id,
      sheetId: snapshot.pivotSource.sheetId,
    },
    pivotTable: {
      definition: snapshot.pivotTable.definition,
      id: snapshot.pivotTable.id,
      name: snapshot.pivotTable.name,
      sheetId: snapshot.pivotTable.sheetId,
      sourceId: snapshot.pivotTable.sourceId,
    },
    slicer: {
      fieldId: slicer.slicer.fieldId,
      id: slicer.id,
      name: slicer.name,
      pivotTableIds: slicer.slicer.pivotTableIds,
      sheetId: slicer.sheetId,
      sourceId: slicer.slicer.sourceId,
    },
    table: {
      columnIds: snapshot.table.columns.map((column) => column.id),
      id: snapshot.table.id,
      name: snapshot.table.name,
      sheetId: snapshot.table.sheetId,
    },
  };
}

export function takeObjectStructuralDurableReferences(
  fixture: ObjectStructuralIntegrityFixture,
) {
  const snapshot = takeObjectStructuralIntegritySnapshot(fixture);
  const chart = snapshot.chart;
  const pivotChart = snapshot.pivotChart;
  const slicer = snapshot.slicer;
  if (!chart || chart.kind !== "chart") throw new Error("Expected chart object.");
  if (!pivotChart || pivotChart.kind !== "chart") throw new Error("Expected PivotChart object.");
  if (!slicer || slicer.kind !== "slicer") throw new Error("Expected slicer object.");
  return structuredClone({
    chart: {
      axes: chart.chart?.axes,
      categorySource: chart.chart?.categorySource,
      series: chart.chart?.series?.map((series) => ({
        bubbleSizeSource: series.bubbleSizeSource,
        nameSource: series.nameSource,
        valuesSource: series.valuesSource,
        xValuesSource: series.xValuesSource,
      })),
      sheetId: chart.sheetId,
      source: chart.chart?.source,
      titleSource: chart.chart?.titleOptions?.source,
    },
    pivotChart: {
      sheetId: pivotChart.sheetId,
      source: pivotChart.chart?.source,
    },
    pivotSource: {
      range: snapshot.pivotSource.range,
      sheetId: snapshot.pivotSource.sheetId,
    },
    pivotTable: {
      sheetId: snapshot.pivotTable.sheetId,
    },
    slicer: {
      fieldId: slicer.slicer.fieldId,
      pivotTableIds: slicer.slicer.pivotTableIds,
      sheetId: slicer.sheetId,
      sourceId: slicer.slicer.sourceId,
    },
    table: {
      range: snapshot.table.range,
      sheetId: snapshot.table.sheetId,
    },
  });
}
