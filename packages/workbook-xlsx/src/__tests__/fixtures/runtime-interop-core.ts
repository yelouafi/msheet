import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {serializeRuntimeXlsxWorkbook} from "../../runtime";
export const INTEROP_CORE_OPTIONS = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
export const INTEROP_CORE_RULES: Extract<WorkbookCommand, {kind: "conditionalFormat.create"}>["definition"][] = [{
    ranges: [{ start: { row: 1, col: 0 }, end: { row: 2, col: 0 } }],
    stopIfTrue: true,
    condition: { type: "cellValue", operator: "greaterThan", value: 10 },
    format: { bold: true, bgColor: "#fee2e2", textColor: "#991b1b" },
  }, {
    ranges: [{ start: { row: 1, col: 0 }, end: { row: 2, col: 0 } }],
    condition: {
      type: "colorScale",
      minColor: "#f8696b",
      min: { type: "min" },
      midColor: "#ffeb84",
      mid: { type: "percentile", value: 50 },
      maxColor: "#63be7b",
      max: { type: "max" },
    },
    format: {},
  }, {
    ranges: [{ start: { row: 1, col: 1 }, end: { row: 2, col: 1 } }],
    condition: { type: "text", operator: "equalTo", value: "Tea" },
    format: { bold: true, textColor: "#7c3aed" },
  }, {
    ranges: [{ start: { row: 1, col: 0 }, end: { row: 2, col: 0 } }],
    condition: {
      type: "dataBar",
      color: "#2563eb",
      negativeColor: "#dc2626",
      axisColor: "#111827",
      showValue: false,
    },
    format: {},
  }];

export async function createInteropCoreWorkbook() {
  const runtime = createWorkbookRuntime(INTEROP_CORE_OPTIONS, error => {throw error;});
  const sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {
    const result = await runtime.execute(command);
    if (result.status !== "committed") throw Error(JSON.stringify({command, result}));
  }
  try {
    await commit({kind: "sheet.rename", sheetId, name: "Core Data"});
    await commit({kind: "sheet.setTabColor", sheetId, color: "#7c3aed"});
    for (const color of ["#123456", "#abcdef"]) await commit({kind: "workbook.rememberColor", color});
    await commit({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Revenue"},
      {row: 1, col: 0, input: "12.5"},
      {row: 2, col: 0, input: "7.5"},
      {row: 3, col: 0, input: "=SUM(A2:A3)"},
      {row: 4, col: 0, input: "2026-08-18"},
      {row: 8, col: 0, input: "=SEQUENCE(2,2,10,5)"},
      {row: 0, col: 1, input: "Product"},
      {row: 0, col: 2, input: "Amount"},
      {row: 1, col: 1, input: "Tea"},
      {row: 1, col: 2, input: "10"},
      {row: 2, col: 1, input: "Coffee"},
      {row: 2, col: 2, input: "20"},
      {row: 0, col: 4, input: "Region"},
      {row: 0, col: 5, input: "Owner"},
      {row: 1, col: 4, input: "East"},
      {row: 1, col: 5, input: "Ada"},
      {row: 2, col: 4, input: "West"},
      {row: 2, col: 5, input: "Lin"},
    ]});
    await commit({kind: "cells.format", sheetId, writes: [
      {row: 0, col: 0, format: {bold: true, italic: true, textColor: "#166534", bgColor: "#dcfce7", align: "center", verticalAlign: "middle", wrapStyle: "wrap"}},
      {row: 1, col: 0, format: {displayFormat: "$#,##0.00"}},
    ]});
    await commit({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: 168}]});
    await commit({kind: "sheet.setDimensions", sheetId, axis: "row", writes: [{index: 0, size: 36}]});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 6, hidden: true}]});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 3, hidden: true}]});
    await commit({kind: "cells.borders", sheetId, writes: [{row: 0, col: 0, side: "bottom", style: {color: "#ff0000", width: 3, lineStyle: "solid"}}]});
    await commit({kind: "sheet.setFreeze", sheetId, rows: 1, cols: 1});
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 1}, end: {row: 2, col: 2}, name: "CoreSales", hasHeaders: true});
    const table = Object.values(runtime.snapshot().document().tables)[0];
    await commit({kind: "table.setTotalsVisible", tableId: table.id, visible: true});
    await commit({kind: "table.setColumnTotal", tableId: table.id, columnId: table.columns[1].id, total: {kind: "aggregate", function: "sum"}});
    await commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 4}, end: {row: 2, col: 5}}, hasHeaders: true, criteria: {4: {type: "equals", value: "East"}}});
    await commit({kind: "filter.set", target: {kind: "table", sheetId, tableId: table.id}, criteria: {1: {type: "equals", value: "Tea"}}});
    await commit({kind: "table.sort", tableId: table.id, keys: [{kind: "value", col: 2, order: "desc"}]});
    await commit({kind: "outline.create", sheetId, axis: "row", start: 10, end: 11, collapsed: true});
    await commit({kind: "outline.create", sheetId, axis: "column", start: 6, end: 7, collapsed: false});
    await commit({kind: "name.setRange", name: "RevenueValues", sheetId, start: {row: 1, col: 0}, end: {row: 2, col: 0}});
    await commit({kind: "name.setRange", name: "LocalRevenue", sheetId, start: {row: 1, col: 0}, end: {row: 2, col: 0}, scope: {kind: "worksheet", sheetId}});
    await commit({kind: "name.setFormula", name: "TaxRate", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=0.2"});
    await commit({kind: "sheet.create", name: "Archive"});
    await commit({kind: "sheet.setVisibility", sheetId: "sheet-2", visibility: "hidden"});
    for (const definition of INTEROP_CORE_RULES) await commit({kind: "conditionalFormat.create", sheetId, position: "last", definition});
    const before = runtime.snapshot(), document = before.document();
    const exported = await serializeRuntimeXlsxWorkbook(document, INTEROP_CORE_OPTIONS);
    if (runtime.snapshot() !== before || JSON.stringify(runtime.snapshot().document()) !== JSON.stringify(document)) throw Error("Export mutated its source");
    return exported;
  } finally {runtime.dispose();}
}
