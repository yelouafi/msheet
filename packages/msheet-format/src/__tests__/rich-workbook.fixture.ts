import {expect} from "vitest";
import {createPivotRangeSource} from "@msheet/pivot";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";

export async function createRichWorkbook() {
  let runtime = createWorkbookRuntime({rows: 40, cols: 16}, error => {throw error;});
  const dataSheetId = "sheet-1", reportSheetId = "sheet-2", sourceId = "native-pivot-source";
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});};
  try {
    await commit({kind: "workbook.setSettings", settings: {currencySymbol: "€", dateOrderPreference: "dmy",
      decimalSeparator: ",", functionLanguage: "en", locale: "fr-FR", thousandsSeparator: " "}});
    await commit({kind: "sheet.create", name: "Sheet2"});
    await commit({kind: "cells.write", sheetId: dataSheetId, writes:
      [["Region", "Product", "Sales"], ["East", "Apples", "10"], ["East", "Pears", "20"], ["West", "Apples", "5"]]
        .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit({kind: "cells.write", sheetId: dataSheetId, writes: [{row: 0, col: 4, input: "=C2+C3+C4"}]});
    const range = {start: {row: 0, col: 0}, end: {row: 3, col: 2}};
    await commit({kind: "name.setRange", name: "SalesData", sheetId: dataSheetId, ...range});
    await commit({kind: "table.create", name: "Orders", sheetId: dataSheetId, ...range});
    await commit({kind: "filter.set", target: {kind: "table", sheetId: dataSheetId, tableId: "table-1"}, criteria: {0: {type: "equals", value: "East"}}});
    await commit({kind: "conditionalFormat.create", sheetId: dataSheetId, definition: {
      ranges: [{start: {row: 1, col: 2}, end: {row: 3, col: 2}}],
      condition: {type: "cellValue", operator: "greaterThan", value: 9}, format: {bgColor: "#dcfce7"}}});
    await commit({kind: "sheet.setPrintSettings", sheetId: dataSheetId, settings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS,
      orientation: "landscape", paperSize: {kind: "preset", id: "a4"}, printGridlines: true, scaling: {kind: "fit-width"},
      printArea: [{start: {row: 0, col: 0}, end: {row: 8, col: 3}}], manualRowBreaks: [4, 8], manualColumnBreaks: [2],
      repeatRows: {start: 0, end: 1}, repeatColumns: {start: 0, end: 0},
      headerFooter: {header: {left: {kind: "sheet-name"}, right: {kind: "date"}}, footer: {center: {kind: "page-number"}}}}});
    await commit({kind: "chart.create", definition: {sheetId: dataSheetId, name: "Sales by region", zIndex: 0,
      anchor: {cell: {row: 6, col: 1}, offsetX: 0, offsetY: 0, width: 420, height: 240},
      chart: {source: {kind: "range", orientation: "columns", sheetId: dataSheetId, range}, type: "column"}}});
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    document.pivotSources[sourceId] = createPivotRangeSource({id: sourceId, sheetId: dataSheetId, range});
    document.customColors = ["#123456"];
    const loaded = loadWorkbookRuntime(document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    runtime.dispose(); runtime = loaded.runtime;
    await commit({kind: "pivot.create", name: "PivotTable1", sheetId: reportSheetId, anchor: {row: 2, col: 0},
      source: {kind: "existing", sourceId}, definition: {columnFieldIds: [sourceId + ":field:2"], filters: [],
        measures: [{caption: "Sum of Sales", id: "sales-sum", sourceFieldId: sourceId + ":field:3", summarizeBy: "sum"}],
        rowFieldIds: [sourceId + ":field:1"]}});
    return runtime;
  } catch (error) {runtime.dispose(); throw error;}
}
