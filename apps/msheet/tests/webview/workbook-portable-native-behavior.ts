import {expect} from "bun:test";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {readNativeTestFile} from "../../../../packages/msheet-format/src/__tests__/helpers/native-test-file";
import {openWorkbookBrowser} from "./workbook-browser";

export async function exercisePortableNativeWorkbook(view: Bun.WebView, origin: string) {
  const ui = await openWorkbookBrowser(view, origin);
  const shortcut = async (key: string, shiftKey = false) => {await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {key: ${JSON.stringify(key)}, ctrlKey: true, shiftKey: ${shiftKey}, bubbles: true, cancelable: true}))`);};
  const name = (value: string) => ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, value);
  const french = () => ui.wait(`JSON.parse(localStorage.getItem('msheet-ui-settings') ?? '{}').displayLanguage`, "fr");
  await view.evaluate(`(() => {window.__portableDownloads = []; const urls = new Map(), create = URL.createObjectURL, click = HTMLAnchorElement.prototype.click;
    URL.createObjectURL = blob => {const url = create(blob); urls.set(url, blob); return url;};
    HTMLAnchorElement.prototype.click = function() {if (this.download && urls.has(this.href)) {window.__portableDownloads.push({blob: urls.get(this.href), name: this.download}); return;} return click.call(this);};})()`);
  // Shift+mod+S opens Save as…; its defaults (the workbook's name, .msheet) are downloaded.
  const save = async (count: number, fileName: string) => {await shortcut("s", true);
    await ui.wait(`!!document.querySelector('[data-testid="workbook-save-as-download"]') && !document.querySelector('[data-testid="lazy-surface-frame"]')`, "true", 15_000);
    await view.click('[data-testid="workbook-save-as-download"]'); await ui.wait(`window.__portableDownloads.length`, String(count));
    expect(await view.evaluate(`window.__portableDownloads[${count - 1}].name`)).toBe(fileName);};
  const open = async (index: number, fileName: string) => {await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
    files.items.add(new File([window.__portableDownloads[${index}].blob], ${JSON.stringify(fileName)})); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);};
  const fresh = async () => {await shortcut("n"); await ui.wait(`['Untitled spreadsheet', 'Feuille de calcul sans titre'].includes(document.querySelector('[data-testid="workbook-name"]')?.textContent)`); await ui.value(""); await ui.saved(); expect(await ui.cell(0, 0)).toBeUndefined();};
  await ui.paste(["Portable original\t=1+2", ...Array.from({length: 8}, (_, index) => `${index + 1}\t=A${index + 2}+3`)].join("\n"));
  await ui.value("Portable original");
  expect(await ui.cell(8, 1)).toMatchObject({input: "=A9+3", value: {kind: "number", value: 11}});
  const original = await ui.document(); await save(1, "Untitled spreadsheet.msheet");
  const bytes = new Uint8Array(await view.evaluate(`window.__portableDownloads[0].blob.arrayBuffer().then(buffer => Array.from(new Uint8Array(buffer)))`) as number[]);
  const native = JSON.parse(await readNativeTestFile(bytes));
  expect(native).toMatchObject({format: "msheet", version: 5});
  expect(native.document.sheets["sheet-1"].cells.pages).toHaveLength(2);
  expect(native.document.sheets["sheet-1"].cells.pages.find((page: unknown[]) => page.length === 8)).toBeDefined();
  expect((await new RuntimeMsheetFormatAdapter({}).import(bytes)).document).toEqual(original);
  expect(await ui.cell(0, 1)).toMatchObject({input: "=1+2", value: {kind: "number", value: 3}});
  await fresh(); await ui.settings({"Display language": "fr"}); await french();
  await open(0, "Quarterly.msheet"); await name("Quarterly"); await ui.value("Portable original"); await french();
  expect(await ui.cell(0, 1)).toMatchObject({input: "=1+2", value: {kind: "number", value: 3}});
  await ui.paste("Portable edited"); await ui.value("Portable edited"); await save(2, "Quarterly.msheet");
  await fresh(); await open(1, "Roundtrip.msheet"); await name("Roundtrip"); await ui.value("Portable edited"); await french();
  expect(await ui.cell(0, 1)).toMatchObject({input: "=1+2", value: {kind: "number", value: 3}});
  expect(await ui.cell(8, 1)).toMatchObject({input: "=A9+3", value: {kind: "number", value: 11}});
  const reopened = await ui.document();
  // A pending undo entry and the current DOM host must survive a rejected open.
  await ui.paste("Edit before rejected open"); await ui.value("Edit before rejected open"); const before = await ui.document();
  await view.evaluate(`(() => {window.__portableGrid = document.querySelector('[data-testid="workbook-grid"]');
    const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer(); files.items.add(new File(['{'], 'broken.msheet'));
    input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await ui.wait(`!!document.querySelector('[role="alert"]')`); await ui.value("Edit before rejected open"); await name("Roundtrip"); await french();
  expect(await view.evaluate(`window.__portableGrid === document.querySelector('[data-testid="workbook-grid"]')`)).toBe(true);
  expect(await ui.document()).toEqual(before); await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'z', ctrlKey: true, bubbles: true, cancelable: true}));})()`); await ui.value("Portable edited"); expect(await ui.document()).toEqual(reopened);
  await view.navigate(origin); await ui.wait(`!!document.querySelector('${ui.grid}')`); await ui.value("Portable edited"); await name("Roundtrip"); await french();
  expect(await ui.document()).toEqual(reopened);
}
