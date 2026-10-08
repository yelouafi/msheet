import {describe, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createChartPointRenderViewModel} from "@msheet/charts";
import type {ChartDefinition} from "@msheet/workbook-runtime";
import {createWorkbookSession, type WorkbookSession} from "../runtime";
const range = (sheetId:string, startRow:number, startCol:number, endRow:number, endCol:number) => ({sheetId, range:{start:{row:startRow,col:startCol},end:{row:endRow,col:endCol}}});
function createEmptyScenario(rows=12, cols=10) {return {session:createWorkbookSession({rows,cols},error=>{throw error;}),sheetId:"sheet-1"};}
async function setCells(session:WorkbookSession,sheetId:string,cells:ReadonlyArray<readonly [number,number,string]>) {
 expect(await session.execute({kind:"cells.write",sheetId,writes:cells.map(([row,col,input])=>({row,col,input}))})).toMatchObject({status:"committed"});
}
async function setRows(session:WorkbookSession,sheetId:string,rows:readonly (readonly string[])[]) {
 await setCells(session,sheetId,rows.flatMap((values,row)=>values.map((input,col)=>[row,col,input] as const)));
}
async function createChart(session:WorkbookSession,sheetId:string,definition:{anchor:{cell:{row:number;col:number}};chart:ChartDefinition["chart"]}) {
 expect(await session.execute({kind:"chart.create",definition:{sheetId,name:"Invariant chart",zIndex:0,anchor:{...definition.anchor,offsetX:12,offsetY:12,width:420,height:260},chart:definition.chart}})).toMatchObject({status:"committed"});
 return session.snapshot().workbook.object("object-1");
}
const visibility=(session:WorkbookSession,sheetId:string,index:number,count:number,hidden:boolean)=>session.execute({kind:"sheet.setAxisVisibility",sheetId,axis:"row",writes:Array.from({length:count},(_,offset)=>({index:index+offset,hidden}))});
function finalizeScenario(session:WorkbookSession,sheetId:string,objectId:string) {
 return {session,sheetId,objectId,
 data:()=>{const data=session.snapshot().workbook.chartData(objectId);return data?{categories:data.categories.map(c=>c.text),series:data.series.map(s=>({...s,pointIndexes:s.points.map(p=>p.index),values:s.points.map(p=>p.y.numericValue),xValues:s.points.map(p=>p.x?.numericValue),bubbleSizes:s.points.map(p=>p.bubbleSize?.numericValue)}))}:null;},
 render:()=>{const chart=session.snapshot().workbook.object(objectId)?.chart;return createChartPointRenderViewModel({data:session.snapshot().workbook.chartData(objectId),fallbackTitle:"Invariant chart",chart:{type:chart?.type,series:chart?.series?.map(({name,color,sourceIndex,style})=>({name,color,sourceIndex,style}))}});},
 setType:(chartType:"pie"|"bubble")=>session.execute({kind:"session.setChartType",objectId,sheetId,expectedRevision:session.snapshot().workbook.revision,chartType}),
 };
}
async function createIndependentPointProjectionScenario() {
  const { session, sheetId } = createEmptyScenario(24, 12);
  try {
  await setCells(session, sheetId, [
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
  const object = await createChart(session, sheetId, {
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
  session.selectSheetObject(object.id);
  return finalizeScenario(session, sheetId, object.id);
  } catch (error) {session.dispose(); throw error;}
}

async function createImplicitBubblePieScenario() {
  const { session, sheetId } = createEmptyScenario();
  try {
  await setRows(session, sheetId, [
    ["Label", "X", "Y", "Size"],
    ["A", "1", "10", "100"],
    ["B", "2", "20", "200"],
  ]);
  const object = await createChart(session, sheetId, {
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
  session.selectSheetObject(object.id);
  return finalizeScenario(session, sheetId, object.id);
  } catch (error) {session.dispose(); throw error;}
}

async function createExplicitBubblePieScenario() {
  const { session, sheetId } = createEmptyScenario();
  try {
  await setRows(session, sheetId, [
    ["Category"],
    ["A"],
    ["B"],
  ]);
  await session.execute({kind: "sheet.create", name: "Roles"});
  const roleSheetId = "sheet-2";
  await setRows(session, roleSheetId, [
    ["X", "Y", "Size"],
    ["1", "10", "100"],
    ["2", "20", "200"],
  ]);
  const object = await createChart(session, sheetId, {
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
  session.selectSheetObject(object.id);
  return finalizeScenario(session, sheetId, object.id);
  } catch (error) {session.dispose(); throw error;}
}


describe("shared chart semantic invariants", () => {

  it("keeps independently projected Bubble points attached to logical categories", async () => {
    const scenario = await createIndependentPointProjectionScenario();
    const { session, sheetId } = scenario;
    try {
    const before = session.snapshot().workbook.document();
    expect(await visibility(session, sheetId, 5, 1, true)).toMatchObject({status: "committed"});

    expect(scenario.data()?.series).toMatchObject([{
      bubbleSizes: [100, 300],
      name: "Projected",
      values: [10, 30],
      xValues: [1, 3],
    }, {
      bubbleSizes: [1000, 1200, 1300],
      name: "Complete",
      values: [110, 120, 130],
      xValues: [11, 12, 13],
    }]);
    const model = scenario.render();
    if (model.kind !== "bubble") throw new Error("Expected Bubble render model");
    expect(model.bubbleSeries[0]?.points.map((point) => ({
      categoryIndex: point.categoryIndex,
      categoryName: point.categoryName,
      value: point.value,
      xValue: point.xValue,
    }))).toEqual([
      { categoryIndex: 0, categoryName: "A", value: 10, xValue: 1 },
      { categoryIndex: 2, categoryName: "C", value: 30, xValue: 3 },
    ]);
    expect(model.bubbleSeries[1]?.points.map((point) => point.categoryName))
      .toEqual(["A", "B", "C"]);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    } finally {session.dispose();}
  });

  it("restores inferred Bubble roles and presentation after a Pie round-trip", async () => {
    const scenario = await createImplicitBubblePieScenario();
    const { objectId, session, sheetId } = scenario;
    try {
    const semanticSeries = () => scenario.data()?.series.map((series) => ({
      bubbleSizes: series.bubbleSizes,
      color: series.color,
      name: series.name,
      pointIndexes: series.pointIndexes,
      presentationIndex: series.presentationIndex,
      sourceIndex: series.sourceIndex,
      values: series.values,
      xValues: series.xValues,
    }));
    const expectedBubbleSeries = [{
      bubbleSizes: [100, 200],
      color: "#123456",
      name: "Authored Y",
      pointIndexes: [0, 1],
      presentationIndex: 1,
      sourceIndex: 1,
      values: [10, 20],
      xValues: [1, 2],
    }];

    expect(semanticSeries()).toEqual(expectedBubbleSeries);
    const initialModel = scenario.render();
    if (initialModel.kind !== "bubble") throw new Error("Expected Bubble render model");
    expect(initialModel.bubbleSeries[0]).toMatchObject({
      color: "#123456",
      name: "Authored Y",
      style: {
        fill: { color: "#234567" },
        line: { color: "#345678", width: 3 },
        marker: { shape: "diamond", size: 9 },
      },
    });

    expect(await session.execute({kind: "session.patchChartPresentation", objectId, sheetId, expectedRevision: session.snapshot().workbook.revision, patch: {dataOptions: {includeHiddenRows: false}}})).toMatchObject({status: "committed"});
    expect(await visibility(session, sheetId, 1, 2, true)).toMatchObject({status: "committed"});
    expect(scenario.data()?.series).toEqual([]);

    expect(await scenario.setType("pie")).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.object(objectId)?.chart).toMatchObject({
      series: [
        {
          color: "#123456",
          name: "Authored Y",
          sourceIndex: 1,
          style: {
            fill: { color: "#234567" },
            line: { color: "#345678", width: 3 },
            marker: { shape: "diamond", size: 9 },
          },
        },
        { sourceIndex: 0 },
        { sourceIndex: 2 },
      ],
      type: "pie",
    });
    expect(await visibility(session, sheetId, 1, 2, false)).toMatchObject({status: "committed"});
    expect(scenario.data()?.series).toMatchObject([{
      color: "#123456",
      name: "Authored Y",
      sourceIndex: 1,
      values: [10, 20],
    }]);

    const pieDocument = session.snapshot().workbook.document();
    expect(await scenario.setType("bubble")).toMatchObject({status: "committed"});
    const bubbleDocument = session.snapshot().workbook.document();
    expect(session.snapshot().workbook.object(objectId)?.chart).toMatchObject({
      series: [
        { sourceIndex: 0 },
        { color: "#123456", sourceIndex: 1 },
        { sourceIndex: 2 },
      ],
      type: "bubble",
    });
    expect(semanticSeries()).toEqual(expectedBubbleSeries);
    const restoredModel = scenario.render();
    if (restoredModel.kind !== "bubble") throw new Error("Expected Bubble render model");
    expect(restoredModel.bubbleSeries[0]).toMatchObject({
      color: "#123456",
      name: "Authored Y",
      style: {
        fill: { color: "#234567" },
        line: { color: "#345678", width: 3 },
        marker: { shape: "diamond", size: 9 },
      },
    });

    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(pieDocument);
    expect(session.snapshot().workbook.object(objectId)?.chart?.type).toBe("pie");
    expect(scenario.data()?.series).toMatchObject([{
      color: "#123456",
      name: "Authored Y",
      sourceIndex: 1,
      values: [10, 20],
    }]);
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(bubbleDocument);
    expect(session.snapshot().workbook.object(objectId)?.chart?.type).toBe("bubble");
    expect(semanticSeries()).toEqual(expectedBubbleSeries);
    const redoneModel = scenario.render();
    if (redoneModel.kind !== "bubble") throw new Error("Expected Bubble render model");
    expect(redoneModel.bubbleSeries[0]).toMatchObject({
      color: "#123456",
      name: "Authored Y",
      style: {
        fill: { color: "#234567" },
        line: { color: "#345678", width: 3 },
        marker: { shape: "diamond", size: 9 },
      },
    });
    } finally {session.dispose();}
  });

  it("keeps explicit Bubble X/Y/size roles dormant through Pie", async () => {
    const scenario = await createExplicitBubblePieScenario();
    const { objectId, session } = scenario;
    try {
    const initialChart = session.snapshot().workbook.object(objectId)?.chart;
    const expectedRoles = {
      bubbleSizes: [100, 200],
      color: "#abcdef",
      name: "Explicit",
      values: [10, 20],
      xValues: [1, 2],
    };
    expect(scenario.data()?.series[0]).toMatchObject(expectedRoles);
    expect(session.snapshot().workbook.object(objectId)?.chart?.source).toBeUndefined();

    expect(await scenario.setType("pie")).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.object(objectId)?.chart).toMatchObject({
      series: [{
        bubbleSizeSource: { range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } } },
        color: "#abcdef",
        name: "Explicit",
        valuesSource: { range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } } },
        xValuesSource: { range: { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } } },
      }],
      type: "pie",
    });
    expect(session.snapshot().workbook.object(objectId)?.chart?.series?.[0]?.sourceIndex)
      .toBeUndefined();
    expect(scenario.data()?.series[0]).toMatchObject({
      color: "#abcdef",
      name: "Explicit",
      values: [10, 20],
    });
    expect(scenario.data()?.categories).toEqual(["A", "B"]);

    const pieDocument = session.snapshot().workbook.document();
    expect(await scenario.setType("bubble")).toMatchObject({status: "committed"});
    const bubbleDocument = session.snapshot().workbook.document();
    expect(session.snapshot().workbook.object(objectId)?.chart).toEqual(initialChart);
    expect(session.snapshot().workbook.object(objectId)?.chart?.source).toBeUndefined();
    expect(scenario.data()?.series[0]).toMatchObject(expectedRoles);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(pieDocument);
    expect(session.snapshot().workbook.object(objectId)?.chart?.type).toBe("pie");
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(bubbleDocument);
    expect(session.snapshot().workbook.object(objectId)?.chart?.type).toBe("bubble");
    expect(session.snapshot().workbook.object(objectId)?.chart).toEqual(initialChart);
    expect(session.snapshot().workbook.object(objectId)?.chart?.source).toBeUndefined();
    expect(scenario.data()?.series[0]).toMatchObject(expectedRoles);
    } finally {session.dispose();}
  });
});
