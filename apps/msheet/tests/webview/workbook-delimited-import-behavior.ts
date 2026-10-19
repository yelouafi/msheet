import {expect} from "bun:test";
import {mkdtemp, readFile, rm} from "node:fs/promises";
import {tmpdir} from "node:os";
import {join, resolve} from "node:path";
import {nativeWorkbookBrowser} from "./native-browser";

/** Real file inputs, keyboard history and filesystem downloads. Evaluation only
 * observes the UI; authored changes use Chrome input through Bun.WebView. */
export async function exerciseDelimitedTextImport(view: Bun.WebView, origin: string) {
  const directory = await mkdtemp(join(tmpdir(), "msheet-delimited-import-"));
  try {
    const ui = await nativeWorkbookBrowser(view, origin), before = await ui.document();
    await view.cdp("Browser.setDownloadBehavior", {behavior: "allow", downloadPath: directory});
    const selectFile = async (path: string, input = "delimited-text-file-input") => {
      const {root} = await view.cdp("DOM.getDocument");
      const {nodeId} = await view.cdp("DOM.querySelector", {nodeId: root.nodeId, selector: `[data-testid="${input}"]`});
      await view.cdp("DOM.setFileInputFiles", {nodeId, files: [path]});
    };
    const selectTextColumns = async () => {
      await ui.wait(`!!document.querySelector('[data-testid="delimited-import-dialog"]')`);
      expect(await view.evaluate(`document.querySelector('[data-testid="delimited-import-formulas"]').checked`)).toBe(false);
      for (const col of [0, 1, 2]) await selectDelimitedColumnText(view, ui, col);
      await view.click('[data-testid="delimited-import-apply"]');
      await ui.wait(`!document.querySelector('[data-testid="delimited-import-dialog"]')`); await ui.saved();
    };
    const download = async (name: string) => {
      const path = join(directory, name), deadline = Date.now() + 8000;
      do {if (await Bun.file(path).exists()) return path; await Bun.sleep(50);} while (Date.now() < deadline);
      throw Error(`Download did not finish: ${name}`);
    };
    const fixture = resolve(import.meta.dir, "../../../../docs/fixtures/spreadsheet-readiness/contacts.csv");
    await selectFile(fixture);
    await ui.wait(`!!document.querySelector('[data-testid="delimited-import-dialog"]')`);
    expect(await ui.document()).toEqual(before);
    await selectTextColumns();
    const imported = await ui.document(), id = imported.sheetOrder.at(-1)!;
    expect(imported.sheetOrder).toHaveLength(2);
    const cells = imported.sheets[id].cells;
    expect(cells).toHaveLength(12);
    for (const [row, col, value] of [[1, 0, "00123"], [1, 1, "+441234567890"], [1, 2, "=1+1"],
      [2, 1, "0123456789"], [2, 2, "TRUE"], [1, 3, "one\ntwo"], [2, 3, "München, 東京"]] as const)
      expect(cells.find(cell => cell.row === row && cell.col === col)?.data.content)
        .toMatchObject({kind: "literal", value, source: {kind: "text"}});
    await view.press("z", {modifiers: ["Meta"]}); await ui.saved(); expect(await ui.document()).toEqual(before);
    await view.press("z", {modifiers: ["Meta", "Shift"]}); await ui.saved(); expect(await ui.document()).toEqual(imported);
    await view.press("s", {modifiers: ["Meta", "Shift"]});
    const native = await download("Untitled spreadsheet.msheet");
    const previousId = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
    await view.press("n", {modifiers: ["Meta"]});
    await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId !== ${JSON.stringify(previousId)}`);
    await selectFile(native, "workbook-open-file");
    await ui.wait(`!!document.querySelector('[role="tab"][data-sheet-id="${id}"]')`);
    await view.click(`[role="tab"][data-sheet-id="${id}"]`); await ui.saved();
    expect((await ui.document()).sheets[id].cells).toEqual(cells);
    await view.click('[aria-controls="app-menu-file"]');
    await ui.wait(`!!document.querySelector('[data-testid="app-menu-submenu-file-download"]')`);
    await view.click('[data-testid="app-menu-submenu-file-download"]');
    await ui.wait(`!!document.querySelector('[data-command-id="file-export-csv"]')`);
    await view.click('[data-command-id="file-export-csv"]');
    const csv = await download("contacts.csv");
    expect(await readFile(csv, "utf8")).toBe((await readFile(fixture, "utf8")).trimEnd());
    await selectFile(csv); await selectTextColumns();
    const reimported = await ui.document();
    expect(reimported.sheetOrder).toHaveLength(3);
    expect(reimported.sheets[reimported.sheetOrder.at(-1)!].cells).toEqual(cells);
    await view.reload(); await ui.saved();
    expect(await ui.document()).toEqual(reimported);
  } finally {await rm(directory, {recursive: true, force: true});}
}

/** Native select type-ahead avoids popup menus that CDP arrow events did not
 * operate on this Mac. It changes the control through browser input, not DOM writes. */
export async function selectDelimitedColumnText(
  view: Bun.WebView, ui: Awaited<ReturnType<typeof nativeWorkbookBrowser>>, col: number,
) {
  const id = `delimited-import-column-${col}`;
  for (let attempt = 0; attempt < 20 && await view.evaluate(`document.activeElement?.dataset.testid`) !== id; attempt++)
    await view.press("Tab");
  await ui.wait(`document.activeElement?.dataset.testid`, id);
  await view.cdp("Input.dispatchKeyEvent", {type: "char", key: "t", code: "KeyT", text: "t", unmodifiedText: "t", windowsVirtualKeyCode: 84});
  await ui.wait(`document.querySelector('[data-testid="${id}"]').value`, "text");
}
