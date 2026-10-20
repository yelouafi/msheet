import {expect, test} from "bun:test";
import {mkdir, mkdtemp, rm} from "node:fs/promises";
import {tmpdir} from "node:os";
import {join, resolve} from "node:path";
import {writeXlsx} from "@msheet/xlsx";
import {importedInsertionBrowser} from "./imported-insertion-browser";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";

test("grows the original Analysis/Sales sheet preserving 120 IDs, shifted total and persistence", async () => {
  const server = await startCompiledWorkbookServer();
  try {
    await using view = new Bun.WebView({width: 1440, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    const ui = await importedInsertionBrowser(view, server.origin);
    await ui.open(resolve(import.meta.dir, "../../../../docs/fixtures/practical-workflows/analysis.xlsx"));
    const before = await ui.document(), sheet = Object.values(before.sheets).find(sheet => sheet.name === "Sales")!;
    expect(sheet.gridRows).toBe(121);
    const ids = sheet.cells.filter(cell => cell.col === 0 && cell.row > 0).sort((a, b) => a.row - b.row).map(cell => cell.data.content);
    expect(ids).toHaveLength(120);
    expect(new Set(ids.map(content => content.kind === "literal" ? content.value : null)).size).toBe(120);
    await ui.goTo("A2"); await ui.command("insert-rows-above", "Insert rows above");
    const after = await ui.document();
    expect(after.sheets[sheet.id].gridRows).toBe(122);
    expect(after.sheets[sheet.id].cells.filter(cell => cell.col === 0 && cell.row > 1).sort((a, b) => a.row - b.row).map(cell => cell.data.content)).toEqual(ids);
    expect(after.sheets[sheet.id].cells.find(cell => cell.row === 121 && cell.col === 0)?.data.content).toMatchObject({value: "S0120"});
    expect(after.results.cells[sheet.id].find(cell => cell.row === 2 && cell.col === 9)?.data.value).toEqual({kind: "number", value: expect.closeTo(4355.2, 8)});
    await ui.history(); expect(await ui.document()).toEqual(before);
    await ui.history(true); expect(await ui.document()).toEqual(after);
    await view.reload(); await ui.saved(); expect(await ui.document()).toEqual(after);
  } finally {server.server.stop(true);}
}, 30000);

test("rejects actual hard-limit external insertion visibly with data, selection and history unchanged after reload", async () => {
  const server = await startCompiledWorkbookServer(), directory = await mkdtemp(join(tmpdir(), "msheet-hard-limit-"));
  try {
    const path = join(directory, "authored-hard-limit.xlsx");
    await Bun.write(path, await writeXlsx({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}], sheets: [{
      name: "Hard limit", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, merges: [], columns: [], rows: [],
      cells: [{row: 0, col: 0, value: {kind: "string", value: "first"}}, {row: 1048575, col: 0, value: {kind: "string", value: "last"}}],
    }]}));
    await using view = new Bun.WebView({width: 1440, height: 900, backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    const ui = await importedInsertionBrowser(view, server.origin);
    await ui.open(path); await ui.goTo("A2");
    const before = await ui.document();
    expect(before.sheets[before.sheetOrder[0]].gridRows).toBe(1048576);
    expect(before.sheets[before.sheetOrder[0]].cells).toHaveLength(2);
    const observation = `({selection:document.querySelector('[data-testid="active-cell-label"]')?.value,
      undo:document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="Undo"]')?.disabled,
      redo:document.querySelector('[data-testid="workbook-command-toolbar"] button[aria-label="Redo"]')?.disabled})`;
    const state = await view.evaluate(observation);
    expect(state).toEqual({selection: "A2", undo: true, redo: true});
    await ui.command("insert-rows-above", "Insert rows above");
    await ui.wait(`Array.from(document.querySelectorAll('[role="alert"]')).some(node =>
      node.textContent.includes('Inserting rows/columns would discard existing cells at the end of the sheet.') && node.getBoundingClientRect().width > 0)`);
    expect(await ui.document()).toEqual(before); expect(await view.evaluate(observation)).toEqual(state);
    const output = resolve(import.meta.dir, "../../../../.tmp/safe-insertion"); await mkdir(output, {recursive: true});
    await Bun.write(resolve(output, "browser-hard-limit-rejection.png"), await view.screenshot({format: "png"}));
    await view.reload(); await ui.saved(); expect(await ui.document()).toEqual(before);
  } finally {server.server.stop(true); await rm(directory, {recursive: true, force: true});}
}, 30000);
