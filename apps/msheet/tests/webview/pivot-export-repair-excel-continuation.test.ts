import {fileURLToPath} from "node:url";
import {expect, test} from "bun:test";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";
import {pivotExportBrowser, pivotState} from "./pivot-export-repair-browser";

// Retained actual Excel AFTER files are the default. Environment overrides
// repeat acceptance with fresh real-Excel saves; missing files always fail.
for (const [kind, variable] of [["minimal", "MSHEET_PIVOT_MINIMAL_AFTER"], ["numeric-rows", "MSHEET_PIVOT_NUMERIC_AFTER"], ["date-rows", "MSHEET_PIVOT_DATE_AFTER"]] as const) {
  test(`actual Excel save/reimport Pivot continuation: ${kind}`, async () => {
    const path = process.env[variable] ?? fileURLToPath(new URL(`../../../../packages/workbook-xlsx/test-data/pivot-export-repair/production-${kind}-excel-resaved.xlsx`, import.meta.url));
    expect(await Bun.file(path).exists()).toBe(true);
    const server = await startCompiledWorkbookServer();
    await using view = new Bun.WebView({width: 1440, height: 1000, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    try {
      const ui = await pivotExportBrowser(view, server.origin);
      await ui.open(path);
      const before = await ui.document(), pivot = pivotState(before);
      expect(pivot.total).toEqual({kind: "number", value: kind === "minimal" ? 25 : 75});
      expect(pivot.report.definition.rowFieldIds).toHaveLength(kind === "minimal" ? 0 : 1);
      await ui.tab(before.sheetOrder[0]!); await ui.edit(kind === "minimal" ? "A2" : "B2", "40");
      const edited = await ui.document(); expect(pivotState(edited).total).toEqual({kind: "number", value: kind === "minimal" ? 25 : 75});
      await ui.tab(pivot.report.sheetId); await ui.goTo("A1"); await ui.button("Refresh", '[data-testid="workbook-pivot-panel"]'); await ui.saved();
      const after = await ui.document(); expect(pivotState(after).total).toEqual({kind: "number", value: kind === "minimal" ? 40 : 90});
      await ui.button("Undo"); await ui.saved(); expect(await ui.document()).toEqual(edited);
      await ui.button("Redo"); await ui.saved(); expect(await ui.document()).toEqual(after);
      const native = await ui.download(`production-${kind}-excel-continued`, true);
      await ui.open(native); expect(await ui.document()).toEqual(after);
    } finally {server.server.stop(true);}
  }, 60000);
}
