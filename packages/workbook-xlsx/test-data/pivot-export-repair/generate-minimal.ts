import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {serializeRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";

const output = process.argv[2];
if (!output) throw Error("Pass an output XLSX path; retained originals must not be overwritten.");
const runtime = createWorkbookRuntime({rows: 12, cols: 12}, error => {throw error;});
async function commit(command: WorkbookCommand) {
  const result = await runtime.execute(command);
  if (result.status !== "committed") throw Error(JSON.stringify(result));
}
try {
  await commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}]});
  await commit({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}],
      style: {styleId: "mediumGreen", showRowHeaders: false, showColumnHeaders: true, bandedRows: true, bandedColumns: true}}});
  const result = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
  await Bun.write(output, result.bytes);
  console.log({output, bytes: result.bytes.byteLength, warnings: result.warnings});
} finally {runtime.dispose();}
