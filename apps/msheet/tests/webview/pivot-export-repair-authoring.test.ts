import {expect, test} from "bun:test";
import {mkdir} from "node:fs/promises";
import {resolve} from "node:path";
import {readXlsx} from "@msheet/xlsx";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {pivotExportBrowser, pivotState, repairOutput} from "./pivot-export-repair-browser";
import {addPivotField} from "./workbook-test-controls";
import {addPivotField} from "./workbook-test-controls";

for (const kind of ["minimal", "numeric-rows", "date-rows"] as const) test(`production Pivot export repair: ${kind}`, async () => {
  await mkdir(repairOutput, {recursive: true});
  const server = await startCompiledWorkbookServer();
  await using view = new Bun.WebView({width: 1440, height: 1000, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
  try {
    const ui = await pivotExportBrowser(view, server.origin);
    const rows = kind === "minimal" ? [["Amount"], ["10"]]
      : [[kind === "date-rows" ? "When" : "Group", "Amount"], [kind === "date-rows" ? "2026-10-21" : "1", "10"], [kind === "date-rows" ? "2026-10-21" : "1", "20"], [kind === "date-rows" ? "2026-10-22" : "2", "30"]];
    for (let r = 0; r < rows.length; r++) for (let c = 0; c < rows[r]!.length; c++) await ui.edit(`${c === 0 ? "A" : "B"}${r + 1}`, rows[r]![c]!);
    const sourceId = (await ui.document()).sheetOrder[0]!;
    await ui.goTo(kind === "minimal" ? "A1:A2" : "A1:B4");
    await ui.command("insert-pivot-table", "PivotTable");
    await ui.wait(`document.querySelector('[role="dialog"] h2')?.textContent === 'Create PivotTable'`);
    // Empty initial placement, then choose exactly the required fields.
    expect(await view.evaluate(`document.querySelector('[role="dialog"] input[type="radio"][value="recommended"]').checked`)).toBe(true);
    await view.click('[role="dialog"] input[type="radio"][value="empty"]');
    await view.click('[role="dialog"] button[type="submit"]');
    await ui.wait(`!!document.querySelector('[data-testid="workbook-pivot-panel"]') && !document.querySelector('[role="dialog"]')`);
    await ui.saved();
    await addPivotField(view, "Amount", "values");
    await ui.wait(`document.querySelectorAll('[data-testid="workbook-pivot-area-values"] [data-pivot-drop-item]').length`, 1);
    if (kind !== "minimal") {
      await addPivotField(view, kind === "date-rows" ? "When" : "Group", "rows");
      await ui.wait(`document.querySelectorAll('[data-testid="workbook-pivot-area-rows"] [data-pivot-drop-item]').length`, 1);
    }
    const authored = await ui.document(), initial = pivotState(authored), total = kind === "minimal" ? 10 : 60;
    expect(initial.total).toEqual({kind: "number", value: total});
    expect(initial.report.definition.rowFieldIds).toHaveLength(kind === "minimal" ? 0 : 1);
    if (kind !== "minimal") expect(initial.result.cells.filter(c => c.coordinates.row.length === 1).map(c => c.value)).toEqual([{kind: "number", value: 30}, {kind: "number", value: 30}]);
    const name = `production-${kind}`;
    const path = await ui.download(name);
    const raw = await readXlsx(new Uint8Array(await Bun.file(path).arrayBuffer()));
    expect(raw.workbook.pivotCaches).toHaveLength(1);
    expect(raw.workbook.sheets.flatMap(s => s.pivotTables ?? [])).toHaveLength(1);
    const native = await ui.download(name, true);
    await ui.open(native); expect(await ui.document()).toEqual(authored);
    await ui.tab(sourceId); await ui.edit(kind === "minimal" ? "A2" : "B2", "25");
    const edited = await ui.document(); expect(pivotState(edited).total).toEqual({kind: "number", value: total});
    await ui.tab(initial.report.sheetId); await ui.goTo("A1"); await ui.button("Refresh", '[data-testid="workbook-pivot-panel"]'); await ui.saved();
    const refreshed = await ui.document(); expect(pivotState(refreshed).total).toEqual({kind: "number", value: kind === "minimal" ? 25 : 75});
    await ui.button("Undo"); await ui.saved(); expect(await ui.document()).toEqual(edited);
    await ui.button("Undo"); await ui.saved(); expect(await ui.document()).toEqual(authored);
    await ui.button("Redo"); await ui.saved(); expect(await ui.document()).toEqual(edited);
    await ui.button("Redo"); await ui.saved(); expect(await ui.document()).toEqual(refreshed);
    const continued = await ui.download(`${name}-continued`, true);
    await ui.open(continued); expect(await ui.document()).toEqual(refreshed);
    // Reopen the original production XLSX and keep authoring/refreshing.
    await ui.open(path);
    const imported = await ui.document(), pivot = pivotState(imported);
    expect(pivot.total).toEqual({kind: "number", value: total});
    await ui.tab(imported.sheetOrder[0]!); await ui.edit(kind === "minimal" ? "A2" : "B2", "40");
    await ui.tab(pivot.report.sheetId); await ui.goTo("A1"); await ui.button("Refresh", '[data-testid="workbook-pivot-panel"]'); await ui.saved();
    expect(pivotState(await ui.document()).total).toEqual({kind: "number", value: kind === "minimal" ? 40 : 90});
    await Bun.write(resolve(repairOutput, `${name}.png`), await view.screenshot({format: "png"}));
  } catch (error) {
    await Bun.write(resolve(repairOutput, `production-${kind}-failure.png`), await view.screenshot({format: "png"}));
    throw error;
  } finally {server.server.stop(true);}
}, 120000);
