import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookChartInsertionReadModel, createWorkbookChartEditor} from "../runtime";
it("authors a stable chart consumer from the full original automatic Pivot result", async () => {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30"); s.goTo("A1:C3");
    const insertion = createWorkbookPivotInsertion(s);
    try {expect(await insertion.submit({name: "PivotTable1", destination: {kind: "newSheet", name: "Sheet2"}, initialFieldPlacement: "automatic"})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    const report = s.snapshot().workbook.pivotEditor("pivot-1")!.report;
    s.goTo("A1:C4");
    const model = getWorkbookChartInsertionReadModel(s.snapshot());
    if (!model.enabled) throw Error("Expected chart insertion");
    expect(model.definition.chart?.source).toEqual({kind: "pivotTableResult", pivotTableId: report.id, orientation: "columns"});
    const before = s.snapshot().workbook.document();
    expect(await s.execute({kind: "session.insertChart", expectedRevision: model.expectedRevision, definition: {...model.definition, anchor: {cell: model.preferredCell, offsetX: 12, offsetY: 12, width: 420, height: 260}}})).toMatchObject({status: "committed"});
    const id = s.snapshot().selectedSheetObjectId!;
    const editor = createWorkbookChartEditor(s, id);
    try {
      expect(s.snapshot().workbook.object(id)?.chart?.source).toEqual({kind: "pivotTableResult", pivotTableId: report.id, orientation: "columns"});
      expect(editor.read()).toMatchObject({sourceKind: "pivotTableResult", sourcePivotTableId: report.id, sourceSheetId: report.sheetId, pivotTableSourceOptions: [{id: report.id, name: report.name, sheetId: report.sheetId, sheetName: "Sheet2"}]});
      const after = s.snapshot().workbook.document(); await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
    } finally {editor.dispose();}
  } finally {s.dispose();}
});

it.each([0x10203040, 0x31415926, 0x5eedc0de, 0x7f4a7c15, 0x9e3779b9, 0xc001d00d])("restores original seeded chart edits and type transformations: %i", async seed => {
  let state = seed >>> 0;
  const integer = (min: number, max: number) => {state = (Math.imul(state, 1664525) + 1013904223) >>> 0; return min + Math.floor(state / 0x100000000 * (max - min + 1));};
  const pointCount = integer(2, 6), orientation = (["columns", "rows"] as const)[integer(0, 1)];
  const targetType = (["line", "area", "scatter", "bubble"] as const)[integer(0, 3)];
  const s = createWorkbookSession({rows: 20, cols: 12}, error => {throw error;});
  const sheetId = "sheet-1", id = "object-1";
  try {
    const writes: {row: number; col: number; input: string}[] = [];
    const write = (row: number, col: number, input: string) => writes.push({row, col, input});
    if (orientation === "columns") {
      ["Category", "S1", "S2", "S3"].forEach((input, col) => write(0, col, input));
      for (let i = 0; i < pointCount; i++) {
        write(i + 1, 0, `P${i + 1}`);
        for (let j = 0; j < 3; j++) write(i + 1, j + 1, String((j + 1) * 100 + integer(1, 50) + i));
      }
    } else {
      write(0, 0, "Category");
      for (let i = 0; i < pointCount; i++) write(0, i + 1, `P${i + 1}`);
      for (let j = 0; j < 3; j++) {
        write(j + 1, 0, `S${j + 1}`);
        for (let i = 0; i < pointCount; i++) write(j + 1, i + 1, String((j + 1) * 100 + integer(1, 50) + i));
      }
    }
    expect(await s.execute({kind: "cells.write", sheetId, writes})).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "chart.create", definition: {sheetId, name: "Seeded chart", zIndex: 0, anchor: {cell: {row: 8, col: 7}, offsetX: 12, offsetY: 12, width: 420, height: 260}, chart: {type: "column", source: {kind: "range", sheetId, orientation, range: {start: {row: 0, col: 0}, end: orientation === "columns" ? {row: pointCount, col: 3} : {row: 3, col: pointCount}}}}}})).toMatchObject({status: "committed"});
    s.selectSheetObject(id);
    const editor = createWorkbookChartEditor(s, id);
    const edit = async (command: () => Promise<boolean>) => {editor.read(); expect(await command()).toBe(true);};
    try {
      const baselineObject = s.snapshot().workbook.object(id), baselineData = s.snapshot().workbook.chartData(id), baseline = s.snapshot().workbook.document();
      await edit(() => editor.commands.setType(id, targetType)); await edit(() => editor.commands.setType(id, "column"));
      const roundTripObject = targetType === "bubble" ? {...baselineObject, chart: {...baselineObject?.chart, source: {...baselineObject?.chart?.source, layout: "bubble"}}} : baselineObject;
      expect(s.snapshot().workbook.object(id)).toEqual(roundTripObject); expect(s.snapshot().workbook.chartData(id)).toEqual(baselineData);
      const editedSeriesIndex = integer(0, 2), editedColor = `#${integer(0, 0xffffff).toString(16).padStart(6, "0")}`;
      await edit(() => editor.commands.setTitle(id, `Seed ${seed}`));
      await edit(() => editor.commands.setSeriesColor(id, editedSeriesIndex, editedColor));
      await edit(() => editor.commands.setSeriesName(id, editedSeriesIndex, {kind: "text", text: `Generated ${editedSeriesIndex + 1}`}));
      await edit(() => editor.commands.setType(id, targetType));
      const editedObject = s.snapshot().workbook.object(id), editedData = s.snapshot().workbook.chartData(id), edited = s.snapshot().workbook.document();
      for (let i = 0; i < 4; i++) await s.undo();
      expect(s.snapshot().workbook.object(id)).toEqual(roundTripObject); expect(s.snapshot().workbook.chartData(id)).toEqual(baselineData);
      for (let i = 0; i < 4; i++) await s.redo();
      expect(s.snapshot().workbook.document()).toEqual(edited); expect(s.snapshot().workbook.object(id)).toEqual(editedObject); expect(s.snapshot().workbook.chartData(id)).toEqual(editedData);
      for (let i = 0; i < 6; i++) await s.undo(); expect(s.snapshot().workbook.document()).toEqual(baseline);
    } finally {editor.dispose();}
  } finally {s.dispose();}
});
