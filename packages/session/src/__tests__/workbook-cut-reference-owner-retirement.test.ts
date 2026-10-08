import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, loadWorkbookSession, type WorkbookSessionCommand} from "../runtime";
import {createPivotRangeSource} from "@msheet/pivot";
const source = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
function chartReferences(sheetId: string, offset = 0) {
  const cell = (row: number, col: number) => ({sheetId, cell: {row: row + offset, col: col + offset}});
  const ref = (col: number) => ({sheetId, range: range(offset, col + offset, offset + 1, col + offset)});
  return {type: "bubble" as const, titleOptions: {source: cell(0, 0)}, axes: {
    primaryCategory: {title: {source: cell(0, 0)}}, primaryValue: {title: {source: cell(0, 1)}},
    secondaryCategory: {title: {source: cell(1, 0)}}, secondaryValue: {title: {source: cell(1, 1)}},
  }, source: {kind: "range" as const, orientation: "columns" as const, sheetId, range: range(offset, offset, offset + 1, offset + 1)},
  categorySource: ref(0), series: [{nameSource: cell(0, 1), xValuesSource: ref(0), valuesSource: ref(1), bubbleSizeSource: ref(1)}]};
}
const kinds = ["qualified references", "formula dependencies", "hyperlink", "named range", "table column", "table total", "Pivot source", "chart references"] as const;
it.each(kinds.flatMap(kind => [false, true].map(cross => ({kind, cross}))))("moves original $kind correctly (cross-sheet: $cross)", async ({kind, cross}) => {
  let s = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
  const execute = async (command: WorkbookSessionCommand) => expect(await s.execute(command)).toMatchObject({status: "committed"});
  const sourceId = `cut-move-pivot-${cross ? "cross-sheet" : "same-sheet"}`;
  let tableId = "";
  try {
    await execute({kind: "sheet.rename", sheetId: source, name: "Inputs"}); await s.pasteText("10\t20\n30\t40");
    if (cross) await s.createSheet("Report"); const target = s.snapshot().activeSheetId;
    if (kind === "qualified references" || kind === "formula dependencies") {
      await execute({kind: "cells.write", sheetId: source, writes: [
        {row: 1, col: 1, input: kind === "qualified references" ? "=inputs!A1" : "=A1*2"},
        {row: 2, col: 7, input: kind === "qualified references" ? "=inputs!A1+SUM('INPUTS'!A1:'inputs'!B2)" : "=B2"},
      ]});
    } else if (kind === "hyperlink") {
      await execute({kind: "cells.write", sheetId: source, writes: [{row: 2, col: 7, input: "Jump"}]});
      await execute({kind: "cells.annotate", sheetId: source, writes: [{row: 2, col: 7, hyperlink: {kind: "range", sheetId: source, range: range(0, 0, 1, 1)}}]});
    } else if (kind === "named range") await execute({kind: "name.setRange", name: "MovedBlock", sheetId: source, ...range(0, 0, 1, 1)});
    else if (kind === "table column" || kind === "table total") {
      await execute({kind: "cells.write", sheetId: source, writes: [{row: 0, col: 6, input: "Label"}, {row: 0, col: 7, input: kind === "table column" ? "Derived" : "Total"}, {row: 1, col: 6, input: "One"}, ...(kind === "table column" ? [{row: 2, col: 6, input: "Two"}] : [{row: 1, col: 7, input: "1"}])]});
      await execute({kind: "table.create", sheetId: source, ...range(0, 6, kind === "table column" ? 2 : 1, 7), name: kind === "table column" ? "MoveDependents" : "MoveTotals"});
      const table = Object.values(s.snapshot().workbook.tables)[0]; tableId = table.id;
      if (kind === "table column") await execute({kind: "table.setColumnFormula", tableId, columnId: table.columns[1].id, formula: "=SUM($A$1:$B$2)", overridePolicy: "replace"});
      else {
        await execute({kind: "table.setTotalsVisible", tableId, visible: true});
        await execute({kind: "table.setColumnTotal", tableId, columnId: table.columns[1].id, total: {kind: "formula", formula: "=SUM(A1:B2)"}});
        const document = JSON.parse(JSON.stringify(s.snapshot().workbook.document()));
        document.tables[tableId].columns[1].total = {function: "sum", customFormula: "=SUM(A1:B2)"};
        const loaded = loadWorkbookSession(document, {}, error => {throw error;}); if (loaded.status !== "loaded") throw Error(loaded.message); expect(loaded.status).toBe("loaded");
        s.dispose(); s = loaded.session;
      }
      expect(s.snapshot().workbook.tables[tableId].columns[1]).toMatchObject(kind === "table column" ? {calculatedFormula: "=SUM($A$1:$B$2)"} : {total: {function: "sum", customFormula: "=SUM(A1:B2)"}});
    } else if (kind === "Pivot source") {
      const document = JSON.parse(JSON.stringify(s.snapshot().workbook.document()));
      document.pivotSources[sourceId] = createPivotRangeSource({id: sourceId, sheetId: source, range: range(0, 0, 1, 1)});
      const loaded = loadWorkbookSession(document, {}, error => {throw error;}); if (loaded.status !== "loaded") throw Error(loaded.message); expect(loaded.status).toBe("loaded");
      s.dispose(); s = loaded.session;
    } else await execute({kind: "chart.create", definition: {sheetId: source, name: "Chart", zIndex: 0, anchor: {cell: {row: 6, col: 6}, offsetX: 12, offsetY: 12, width: 420, height: 260}, chart: chartReferences(source)}});
    s.activateSheet(source); s.goTo("A1:B2"); expect(s.cutSelection()).toMatchObject({status: "cut"}); s.activateSheet(target); s.goTo("D4"); const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"}); const after = s.snapshot(), qualifier = cross ? "Report!" : "";
    switch (kind) {
      case "qualified references":
        expect(after.workbook.cell(target, {row: 4, col: 4})?.input).toBe("=D4");
        expect(after.workbook.cell(source, {row: 2, col: 7})?.input).toBe(`=${qualifier}D4+SUM(${qualifier}D4:E5)`); break;
      case "formula dependencies":
        expect(after.workbook.cell(target, {row: 4, col: 4})).toMatchObject({input: "=D4*2", value: {kind: "number", value: 20}});
        expect(after.workbook.cell(source, {row: 2, col: 7})).toMatchObject({input: `=${qualifier}E5`, value: {kind: "number", value: 20}}); break;
      case "hyperlink": expect(after.workbook.cell(source, {row: 2, col: 7})?.hyperlink).toEqual({kind: "range", sheetId: target, range: range(3, 3, 4, 4)}); break;
      case "named range": expect(Object.values(after.workbook.namedRanges).find(n => n.name === "MovedBlock")).toMatchObject({sheetId: target, ...range(3, 3, 4, 4)}); break;
      case "table column": expect(after.workbook.tables[tableId].columns[1].calculatedFormula).toBe(`=SUM(${qualifier}$D$4:$E$5)`); break;
      case "table total": expect(after.workbook.tables[tableId].columns[1].total?.customFormula).toBe(`=SUM(${qualifier}D4:E5)`); break;
      case "Pivot source": expect(after.workbook.document().pivotSources[sourceId]).toMatchObject({sheetId: target, range: range(3, 3, 4, 4)}); break;
      case "chart references": {
        const chart = after.workbook.object("object-1")?.chart, expected = chartReferences(target, 3);
        expect({axes: chart?.axes, source: chart?.source, categorySource: chart?.categorySource, series: chart?.series, titleOptions: chart?.titleOptions}).toEqual({axes: expected.axes, source: expected.source, categorySource: expected.categorySource, series: expected.series, titleOptions: expected.titleOptions}); break;
      }
    }
    expect(after.workbook.cell(source, {row: 0, col: 0})).toBeUndefined(); expect(after.workbook.cell(source, {row: 1, col: 1})).toBeUndefined();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
