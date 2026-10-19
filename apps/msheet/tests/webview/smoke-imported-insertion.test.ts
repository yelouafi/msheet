import {expect, test} from "bun:test";
import {mkdir} from "node:fs/promises";
import {resolve} from "node:path";
import {nativeWorkbookBrowser} from "./native-browser";
import {startCompiledWorkbookServer} from "./compiled-workbook-server";

test("rejects overflowing insertion in an imported sheet visibly and retains its saved data on reload", async () => {
  const server = await startCompiledWorkbookServer();
  try {
    await using view = new Bun.WebView({width: 1440, height: 900,
      backend: {type: "chrome", url: false}, dataStore: "ephemeral"});
    const ui = await nativeWorkbookBrowser(view, server.origin);
    const previous = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId`);
    const {root} = await view.cdp("DOM.getDocument");
    const {nodeId} = await view.cdp("DOM.querySelector", {nodeId: root.nodeId, selector: '[data-testid="workbook-open-file"]'});
    await view.cdp("DOM.setFileInputFiles", {nodeId,
      files: [resolve(import.meta.dir, "../../../../docs/fixtures/practical-workflows/analysis.xlsx")]});
    await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId !== ${JSON.stringify(previous)}`);
    await ui.saved();
    const before = await ui.document(), sheet = Object.values(before.sheets).find(sheet => sheet.name === "Sales")!;
    expect(sheet.gridRows).toBe(121);
    const ids = sheet.cells.filter(cell => cell.col === 0 && cell.row > 0)
      .map(cell => cell.data.content.kind === "literal" ? cell.data.content.value : null);
    expect(ids).toHaveLength(120);
    expect(new Set(ids).size).toBe(120);
    expect(ids).toContain("S0120");
    const total = before.results.cells[sheet.id].find(cell => cell.row === 1 && cell.col === 9)?.data.value;
    expect(total).toMatchObject({kind: "number"});
    if (!total || typeof total !== "object" || total.kind !== "number") throw Error("Expected sales total");
    expect(total.value).toBeCloseTo(4355.2, 8);
    await ui.goTo("A2");
    await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
    await view.click('[data-testid="command-finder-input"]');
    await view.type("Insert rows above");
    const option = '[role="option"][data-command-id="insert-rows-above"]';
    await ui.wait(`!!document.querySelector('${option}:not(:disabled)')`);
    await view.click(option);
    await ui.wait(`Array.from(document.querySelectorAll('[role="alert"]')).some(node =>
      node.textContent.includes('Inserting rows/columns would discard existing cells at the end of the sheet.') &&
      node.getBoundingClientRect().width > 0)`);
    expect(await ui.document()).toEqual(before);
    const output = resolve(import.meta.dir, "../../../../.tmp/insertion-fix");
    await mkdir(output, {recursive: true});
    await Bun.write(resolve(output, "browser-rejection.png"), await view.screenshot({format: "png"}));
    await view.reload(); await ui.saved();
    expect(await ui.document()).toEqual(before);
  } finally {server.server.stop(true);}
}, 30000);
