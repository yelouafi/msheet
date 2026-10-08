import {expect} from "bun:test";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
import {openWorkbookBrowser} from "./workbook-browser";

export async function exerciseXlsxHiddenRows(view: Bun.WebView, origin: string) {
  const runtime = createWorkbookRuntime({rows: 10, cols: 5, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  let bytes: Uint8Array;
  try {
    const commit = async (command: WorkbookCommand) => expect((await runtime.execute(command)).status).toBe("committed");
    await commit({kind: "sheet.create", name: "Dependent"});
    const [sourceId, dependentId] = runtime.snapshot().document().sheetOrder;
    await commit({kind: "cells.write", sheetId: sourceId!, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "7"}]});
    await commit({kind: "cells.write", sheetId: dependentId!, writes: [{row: 0, col: 0, input: "Visible amount"}, {row: 1, col: 0, input: "=SUBTOTAL(109,Sheet1!A2)"}]});
    const range = {start: {row: 0, col: 0}, end: {row: 1, col: 0}};
    await commit({kind: "filter.set", target: {kind: "range", sheetId: sourceId!}, range, hasHeaders: true, criteria: {0: {type: "greaterThan", value: 5}}});
    await commit({kind: "sheet.setAxisVisibility", sheetId: sourceId!, axis: "row", writes: [{index: 1, hidden: true}]});
    await commit({kind: "filter.set", target: {kind: "range", sheetId: dependentId!}, range, hasHeaders: true, criteria: {0: {type: "lessThan", value: 5}}});
    await commit({kind: "sheet.setAxisVisibility", sheetId: dependentId!, axis: "row", writes: [{index: 1, hidden: true}]});
    const exported = await new RuntimeWorkbookXlsxAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}).export(runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([]); bytes = exported.bytes;
  } finally {runtime.dispose();}
  const ui = await openWorkbookBrowser(view, origin);
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
    files.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Hidden rows.xlsx')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, "Hidden rows");
  await ui.saved();
  const document = await ui.document();
  for (const id of document.sheetOrder) expect(document.sheets[id]!.hiddenRows?.[1]).toBe(true);
  const dependentId = document.sheetOrder.find(id => document.sheets[id]!.name === "Dependent")!;
  expect(document.results.cells[dependentId]!.find(cell => cell.row === 1 && cell.col === 0)?.data.value).toEqual({kind: "number", value: 0});
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`);
  expect(await ui.document()).toEqual(document);
}
