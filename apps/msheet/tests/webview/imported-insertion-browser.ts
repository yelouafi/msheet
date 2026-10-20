import {expect} from "bun:test";
import {readdir} from "node:fs/promises";
import {resolve} from "node:path";
import {nativeWorkbookBrowser} from "./native-browser";

/** Real file inputs and UI commands. Document reads only observe saved output. */
export async function importedInsertionBrowser(view: Bun.WebView, origin: string) {
  const ui = await nativeWorkbookBrowser(view, origin);
  const open = async (path: string) => {
    const previous = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId`);
    const {root} = await view.cdp("DOM.getDocument");
    const {nodeId} = await view.cdp("DOM.querySelector", {nodeId: root.nodeId, selector: '[data-testid="workbook-open-file"]'});
    await view.cdp("DOM.setFileInputFiles", {nodeId, files: [path]});
    await ui.wait(`document.querySelector('[data-testid="workbook-workspace"]')?.dataset.workbookId !== ${JSON.stringify(previous)}`);
    await ui.saved();
  };
  const replace = async (selector: string, text: string) => {
    await view.click(selector);
    await view.cdp("Input.dispatchKeyEvent", {type: "keyDown", key: "a", code: "KeyA", modifiers: 4, commands: ["SelectAll"]});
    await view.cdp("Input.dispatchKeyEvent", {type: "keyUp", key: "a", code: "KeyA", modifiers: 4});
    await view.type(text);
  };
  const command = async (id: string, query: string) => {
    await view.click('[data-testid="workbook-command-toolbar"] button[aria-label^="Search commands"]');
    await replace('[data-testid="command-finder-input"]', query);
    const selector = `[role="option"][data-command-id="${id}"]`;
    await ui.wait(`!!document.querySelector('${selector}:not(:disabled)')`);
    await view.click(selector);
    await ui.wait(`!document.querySelector('[data-testid="command-finder-layer"]')`);
    await ui.saved();
  };
  const edit = async (reference: string, input: string) => {
    await ui.goTo(reference); await replace(ui.formula, input); await view.press("Enter");
    await ui.goTo(reference); await ui.value(input); await ui.saved();
  };
  const history = async (redo = false) => {
    await view.click(`[data-testid="workbook-command-toolbar"] button[aria-label="${redo ? "Redo" : "Undo"}"]`);
    await ui.saved();
  };
  const download = async (directory: string, extension: string, id: string, query: string) => {
    await view.cdp("Browser.setDownloadBehavior", {behavior: "allow", downloadPath: directory});
    await command(id, query);
    const deadline = Date.now() + 10000;
    let files: string[] = [];
    do {files = (await readdir(directory)).filter(name => name.endsWith(extension)); if (files.length) break; await Bun.sleep(50);} while (Date.now() < deadline);
    expect(files).toHaveLength(1);
    return resolve(directory, files[0]);
  };
  return {...ui, open, command, edit, history, download};
}
