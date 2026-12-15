import {expect} from "vitest";
import {createWorkbookSession, type WorkbookSessionCommand} from "../../runtime";
export async function createObjectStructuralIntegrityFixture() {
  const session = createWorkbookSession({rows: 50, cols: 36}, error => {throw error;});
  const sourceSheetId = "sheet-1", reportSheetId = "sheet-2", archiveSheetId = "sheet-3";
  const execute = async (command: WorkbookSessionCommand) => expect(await session.execute(command)).toMatchObject({status: "committed"});
  const matrix = async (row: number, col: number, rows: string[][]) => execute({
    kind: "cells.write", sheetId: sourceSheetId,
    writes: rows.flatMap((values, y) => values.map((input, x) => ({row: row + y, col: col + x, input}))),
  });

  try {
    await execute({kind: "sheet.rename", sheetId: sourceSheetId, name: "Source"});
    await execute({kind: "sheet.create", name: "Report"});
    await execute({kind: "sheet.create", name: "Archive"});
    await matrix(2, 2, [["Region", "Product", "Sales"], ["East", "Apples", "10"], ["West", "Pears", "20"], ["East", "Pears", "30"]]);
    await execute({kind: "table.create", sheetId: sourceSheetId, name: "SalesTable", hasHeaders: true, start: {row: 2, col: 2}, end: {row: 5, col: 4}});
    const tableId = Object.keys(session.snapshot().workbook.tables)[0];
    await execute({kind: "filter.set", target: {kind: "table", sheetId: sourceSheetId, tableId}, criteria: {2: {type: "equals", value: "East"}}});
    await matrix(8, 6, [["Status", "Amount"], ["Open", "10"], ["Closed", "20"], ["Open", "30"]]);
    await execute({kind: "filter.set", target: {kind: "range", sheetId: sourceSheetId}, range: {start: {row: 8, col: 6}, end: {row: 11, col: 7}}, criteria: {6: {type: "equals", value: "Open"}}});
    await matrix(14, 9, [["Region", "Product", "Sales"], ["East", "Apples", "10"], ["East", "Pears", "20"], ["West", "Apples", "5"]]);
    await execute({kind: "pivot.create", name: "Structural Pivot", sheetId: reportSheetId, anchor: {row: 8, col: 2},
      source: {kind: "range", sheetId: sourceSheetId, range: {start: {row: 14, col: 9}, end: {row: 17, col: 11}}, fieldIds: ["region", "product", "sales"], refreshPolicy: "manual"},
      definition: {columnFieldIds: ["product"], rowFieldIds: ["region"], filters: [], measures: [{id: "structural-sales-sum", caption: "Sum of Sales", sourceFieldId: "sales", summarizeBy: "sum"}]},
    });
    await matrix(20, 13, [["Quarter", "Revenue", "Margin"], ["Q1", "100", "40"], ["Q2", "120", "45"], ["Q3", "140", "50"]]);
    await matrix(20, 17, [["Forecast"], ["110"], ["130"], ["150"]]);
    await execute({kind: "chart.create", definition: {
      sheetId: reportSheetId, name: "Structural chart", zIndex: 0,
      anchor: {cell: {row: 8, col: 15}, offsetX: 0, offsetY: 0, height: 260, width: 420},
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
        sourceLine: {sheetId: sourceSheetId, range: {start: {row: 21, col: 14}, end: {row: 23, col: 14}}},
      }, {
        color: "#dc3912",
        name: "Margin",
        sourceLine: {sheetId: sourceSheetId, range: {start: {row: 21, col: 15}, end: {row: 23, col: 15}}},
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
    }});
    await execute({kind: "chart.create", definition: {
      sheetId: reportSheetId, name: "Structural PivotChart", zIndex: 1,
      anchor: {cell: {row: 16, col: 15}, offsetX: 0, offsetY: 0, height: 260, width: 420},
      chart: {type: "column", pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "pivot-1", orientation: "columns"}},
    }});
    await execute({kind: "slicer.create", definition: {
      sheetId: reportSheetId, name: "Structural slicer", zIndex: 2,
      anchor: {cell: {row: 24, col: 15}, offsetX: 0, offsetY: 0, height: 260, width: 220},
      slicer: {sourceId: "pivot-source-1", fieldId: "region", pivotTableIds: ["pivot-1"]},
    }});

return {session,sourceSheetId,reportSheetId,archiveSheetId,tableId,chartId:"object-1",pivotChartId:"object-2",slicerId:"object-3",pivotTableId:"pivot-1",pivotSourceId:"pivot-source-1"};
  } catch (error) {session.dispose(); throw error;}
}
export type ObjectStructuralIntegrityFixture = Awaited<ReturnType<typeof createObjectStructuralIntegrityFixture>>;
export function takeObjectStructuralIntegritySnapshot(fixture: ObjectStructuralIntegrityFixture) {
const {session,sourceSheetId,reportSheetId,archiveSheetId,tableId,chartId,pivotChartId,slicerId,pivotTableId,pivotSourceId}=fixture;
const workbook=session.snapshot().workbook, document=workbook.document();
const pivotSource=document.pivotSources[pivotSourceId], pivotTable=document.pivotTables[pivotTableId];
if(pivotSource.kind!=="range")throw Error("Expected range source");
const chartData=(id:string)=> {const data=workbook.chartData(id); if(!data)throw Error("Expected chart data");return {categories:data.categories.map(category=>category.text),series:data.series.map(s=>({name:s.name,semanticKey:s.semanticKey,sourceIndex:s.sourceIndex,pointIndexes:s.points.map(p=>p.index),values:s.points.map(p=>p.y.numericValue)}))};};
return structuredClone({chart:document.sheetObjects[chartId],chartData:chartData(chartId),pivotChart:document.sheetObjects[pivotChartId],pivotChartData:chartData(pivotChartId),slicer:document.sheetObjects[slicerId],table:document.tables[tableId],filteredRows:workbook.sheet(sourceSheetId).filteredRows,worksheetFilter:Object.values(document.sheets[sourceSheetId].filters ?? {})[0],pivotSource:{fieldIds:pivotSource.fieldIds,id:pivotSource.id,kind:pivotSource.kind,range:pivotSource.range,sheetId:pivotSource.sheetId},pivotTable:{anchor:pivotTable.anchor,definition:pivotTable.definition,id:pivotTable.id,name:pivotTable.name,sheetId:pivotTable.sheetId,sourceId:pivotTable.sourceId},sheetNames:{source:document.sheets[sourceSheetId].name,report:document.sheets[reportSheetId].name,archive:document.sheets[archiveSheetId].name},sheetOrder:document.sheetOrder});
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
