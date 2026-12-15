import {expect} from "bun:test";
import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openWorkbookBrowser} from "./workbook-browser";
import {cellMenu} from "./workbook-context-menu-behavior";

export async function exercisePivotCellShiftGuards(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin), sheetId = "sheet-1";
  const runtime = createWorkbookRuntime({rows: 100, cols: 20}, error => {throw error;});
  let bytes: Uint8Array;
  try {
    const commands: WorkbookCommand[] = [
      {kind: "workbook.setSettings", settings: {workbookName: "Pivot cell guards"}},
      {kind: "cells.write", sheetId, writes: [["Region", "Units", "Sales"], ["East", "2", "20"], ["West", "3", "30"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))},
      {kind: "pivot.createOnNewSheet", name: "Regional totals", sheetName: "Pivot report", source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "units", "sales"], refreshPolicy: "manual"},
        definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "units-sum", sourceFieldId: "units", caption: "Sum of Units", summarizeBy: "sum"}, {id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}},
    ];
    for (const command of commands) expect((await runtime.execute(command)).status).toBe("committed");
    const report = runtime.snapshot().pivotReports()[0];
    expect(runtime.snapshot().cell(report.sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 2});
    bytes = (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes;
  } finally {runtime.dispose();}
  await view.evaluate(`(() => {const data = new DataTransfer(); data.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Pivot guards.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, "Pivot cell guards");
  await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-sheet-tabs"] [role="tab"]')).find(tab => tab.textContent.trim() === 'Pivot report').click()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-sheet-tabs"] [role="tab"][aria-selected="true"]')?.textContent.trim()`, "Pivot report");
  await ui.goTo("B2"); const before = await ui.document();
  for (const [menu, submenu, command] of [["insert", "insert-cells", "insert-cells"], ["edit", "edit-delete", "delete-cells"]]) {
    await view.click(`[aria-controls="app-menu-${menu}"]`); await view.click(`[data-testid="app-menu-submenu-${submenu}"]`);
    await ui.wait(`document.querySelector('[role="menu"] [data-command-id="${command}"]')?.disabled`);
    if (menu === "insert") await Bun.write(new URL("../../../../.tmp/pivot-cell-guard-menu-preview.png", import.meta.url), await view.screenshot({format: "png"}));
    await ui.key("Escape"); await ui.key("Escape");
  }
  for (const command of ["insert-cells", "delete-cells"]) {
    await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
    await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "command-finder-input"); await view.type(command.replaceAll("-", " "));
    await ui.wait(`document.querySelector('[role="option"][data-command-id="${command}"]')?.disabled`); await ui.key("Escape");
  }
  await cellMenu(view, 1, 1);
  // Every Insert and Delete option is guarded here, so both cell-menu submenus are disabled.
  for (const operation of ["insert", "delete"])
    await ui.wait(`document.querySelector('[data-testid="workbook-context-${operation}-trigger"]')?.disabled`);
  await ui.key("Escape"); expect(await ui.document()).toEqual(before);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); expect(await ui.document()).toEqual(before);
}
