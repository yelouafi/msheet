import {expect} from "bun:test";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {runMenuCommand} from "./workbook-test-controls";

/** The same everyday lifecycle runs against development and compiled hosts.
 * All authored changes go through browser controls; downloads supply the oracle. */
export async function exerciseWorkbookFileLifecycle(view: Bun.WebView, origin: string) {
  const wait = async (expression: string, expected = "true") => {
    const deadline = Date.now() + 5000;
    let actual = "";
    do {actual = String(await view.evaluate(expression) ?? ""); if (actual === expected) return; await Bun.sleep(50);} while (Date.now() < deadline);
    expect(actual).toBe(expected);
  };
  const key = async (key: string, shiftKey = false) => {await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {key: ${JSON.stringify(key)}, ctrlKey: true, shiftKey: ${shiftKey}, bubbles: true, cancelable: true}))`);};
  const goTo = async (reference: string) => {
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="active-cell-label"]'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(reference)});
      input.dispatchEvent(new Event('input', {bubbles: true})); input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
    await wait(`document.activeElement !== document.querySelector('[data-testid="active-cell-label"]') && document.querySelector('[data-testid="active-cell-label"]')?.value === ${JSON.stringify(reference)}`);
  };
  const paste = async (text: string) => {await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', ${JSON.stringify(text)});
    grid.dispatchEvent(new ClipboardEvent('paste', {clipboardData: data, bubbles: true, cancelable: true}));})()`);};
  const inputAt = async (cell: string, value: string) => {await goTo(cell); await wait(`document.querySelector('textarea[aria-label="Formula bar"]')?.value`, value);};
  const saved = () => wait(`document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState`, "saved");
  const saveCopy = async (count: number) => {
    // Shift+mod+S opens Save as…; its defaults (the workbook's name and source format) are downloaded.
    await key("s", true);
    await wait(`!!document.querySelector('[data-testid="workbook-save-as-download"]') && !document.querySelector('[data-testid="lazy-surface-frame"]')`);
    await view.click('[data-testid="workbook-save-as-download"]'); await wait(`String(window.__lifecycleDownloads.length)`, String(count));
  };
  const downloadedDocument = async (index: number) => {
    const bytes = await view.evaluate(`window.__lifecycleDownloads[${index}].blob.arrayBuffer().then(buffer => Array.from(new Uint8Array(buffer)))`) as number[];
    return (await new RuntimeMsheetFormatAdapter({}).import(new Uint8Array(bytes))).document;
  };
  const newWorkbook = async (createsEntry = true) => {
    const previousId = await view.evaluate(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId`);
    await key("n");
    await wait(`document.querySelector('[data-testid="workbook-workspace"]').dataset.workbookId ${createsEntry ? "!==" : "==="} ${JSON.stringify(previousId)}`);
    await wait(`document.querySelector('textarea[aria-label="Formula bar"]')?.value === '' && document.querySelector('[data-testid="active-cell-label"]')?.value === 'A1' && Array.from(document.querySelectorAll('button')).find(button => (button.textContent === 'Undo' || button.getAttribute('aria-label') === 'Undo'))?.disabled === true`);
    await saved();
  };
  const openCopy = async (index: number, name: string) => {
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-open-file"]');
      const data = new DataTransfer(); data.items.add(new File([window.__lifecycleDownloads[${index}].blob], ${JSON.stringify(name)}));
      input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await wait(`document.querySelector('textarea[aria-label="Formula bar"]')?.value`, "Region"); await saved();
  };
  await view.navigate(origin);
  await wait(`!!document.querySelector('[data-testid="workbook-open-file"]') && !!document.querySelector('[data-testid="app-menu-bar"]')`);
  await view.evaluate(`(() => {
    window.__lifecycleDownloads = []; const urls = new Map(), create = URL.createObjectURL, click = HTMLAnchorElement.prototype.click;
    URL.createObjectURL = blob => {const url = create(blob); urls.set(url, blob); return url;};
    HTMLAnchorElement.prototype.click = function() {if (this.download && urls.has(this.href)) {
      window.__lifecycleDownloads.push({blob: urls.get(this.href), name: this.download}); return;
    } return click.call(this);};
  })()`);
  await paste("Region\tAmount"); await inputAt("B1", "Amount"); await saved();
  await saveCopy(1); expect(await view.evaluate(`window.__lifecycleDownloads[0].name`)).toBe("Untitled spreadsheet.msheet");
  await newWorkbook();
  // The browser shortcut reaches the actual hidden file input.
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-open-file"]'); input.click = () => {window.__lifecyclePicker = true;};})()`);
  await key("o"); expect(await view.evaluate(`window.__lifecyclePicker`)).toBe(true);
  await openCopy(0, "Lifecycle.msheet");
  await goTo("A2");
  await runMenuCommand(view, "data-validation");
  // The data validation panel starts at "Any value"; the invalid behavior sits under "More options".
  await wait(`!!document.querySelector('[data-testid="data-validation-source-kind"]')`);
  await view.evaluate(`(() => {const kind = document.querySelector('[data-testid="data-validation-source-kind"]');
    Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set.call(kind, 'literal'); kind.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await wait(`!!document.querySelector('[data-testid="data-validation-values-input"]')`);
  await view.click('[data-testid="data-validation-more-options"] [data-panel-section-toggle]');
  await wait(`!!document.querySelector('[data-testid="data-validation-invalid-behavior"]')`);
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="data-validation-values-input"]');
    Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value').set.call(input, 'North\\nSouth'); input.dispatchEvent(new Event('input', {bubbles: true}));
    const select = document.querySelector('[data-testid="data-validation-invalid-behavior"]'); Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value').set.call(select, 'reject'); select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await view.evaluate(`Array.from(document.querySelector('[role="complementary"][aria-label="Data validation"]').querySelectorAll('button')).find(button => button.textContent === 'Save').click()`);
  await wait(`!!document.querySelector('[data-testid="workbook-validation-dropdown"]')`);
  await view.click('[data-testid="workbook-validation-dropdown"]');
  await wait(`!!document.querySelector('[role="menuitemradio"]')`);
  await view.evaluate(`Array.from(document.querySelectorAll('[role="menuitemradio"]')).find(button => button.textContent.trim() === 'South').click()`);
  await inputAt("A2", "South"); await goTo("B2"); await paste("1250"); await inputAt("B2", "1250");
  await goTo("A3"); await paste("North\t=B2*2"); await inputAt("B3", "=B2*2"); await saved();
  await key("p");
  await wait(`document.querySelector('[data-testid="print-preview"]')?.getAttribute('aria-busy') === 'false'`);
  expect(await view.evaluate(`document.querySelector('[data-testid="print-preview"]').textContent.includes('South')`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="print-preview"]').textContent.includes('2500')`)).toBe(true);
  await view.evaluate(`(() => {const select = document.querySelector('[data-testid="print-orientation"]'); select.value = 'landscape'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await wait(`document.querySelector('[data-testid="print-preview"]')?.getAttribute('aria-busy') === 'false' && document.querySelector('[data-testid="print-orientation"]')?.value === 'landscape'`);
  await view.evaluate(`window.print = () => {window.__lifecyclePrinted = true;}`);
  await view.click('[data-testid="print-browser-button"]'); expect(await view.evaluate(`window.__lifecyclePrinted`)).toBe(true);
  await view.click('button[aria-label="Close print preview"]'); await wait(`!document.querySelector('[data-testid="print-preview"]')`);
  await saved(); await saveCopy(2);
  const savedDocument = await downloadedDocument(1), savedSheet = savedDocument.sheets[savedDocument.sheetOrder[0]!]!;
  expect(savedSheet.dataValidationRules).toHaveLength(1);
  const savedCondition = savedSheet.dataValidationRules![0]!.condition;
  expect({name: await view.evaluate(`window.__lifecycleDownloads[1].name`), orientation: savedSheet.printSettings?.orientation,
    validation: savedCondition.kind === "list" && savedCondition.source.kind === "literal" ? savedCondition.source.values : null})
    .toEqual({name: "Lifecycle.msheet", orientation: "landscape", validation: ["North", "South"]});
  await newWorkbook(); await openCopy(1, "Lifecycle-roundtrip.msheet");
  await inputAt("B2", "1250"); await inputAt("B3", "=B2*2"); await inputAt("A2", "South");
  await saveCopy(3);
  const reopenedDocument = await downloadedDocument(2), reopenedSheet = reopenedDocument.sheets[reopenedDocument.sheetOrder[0]!]!;
  expect(reopenedSheet.dataValidationRules).toHaveLength(1);
  const reopenedCondition = reopenedSheet.dataValidationRules![0]!.condition;
  expect({orientation: reopenedSheet.printSettings?.orientation,
    validation: reopenedCondition.kind === "list" && reopenedCondition.source.kind === "literal" ? reopenedCondition.source.values : null})
    .toEqual({orientation: "landscape", validation: ["North", "South"]});
  expect(await view.evaluate(`window.__lifecycleDownloads[2].name`)).toBe("Lifecycle-roundtrip.msheet");
  await newWorkbook(); await saveCopy(4);
  expect(await view.evaluate(`window.__lifecycleDownloads[3].name`)).toBe("Untitled spreadsheet.msheet");
  // A slow open locks the workspace (owner, 2026-10-28): Escape cancels it, and
  // a read that finishes after the cancel must not replace the new workbook.
  await view.evaluate(`(() => {
    const read = File.prototype.arrayBuffer;
    File.prototype.arrayBuffer = function() {
      if (this.name !== 'Delayed.msheet') return read.call(this);
      return new Promise(resolve => {window.__releaseLifecycleOpen = async () => {resolve(await read.call(this));};});
    };
    const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
    files.items.add(new File([window.__lifecycleDownloads[2].blob], 'Delayed.msheet'));
    input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
  })()`);
  await wait(`typeof window.__releaseLifecycleOpen === 'function'`);
  await wait(`!!document.querySelector('[data-testid="workbook-workspace"]')?.closest('[inert]')`);
  await wait(`!!document.querySelector('button[aria-keyshortcuts="Escape"]')`);
  await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true, cancelable: true}))`);
  await wait(`!document.querySelector('[data-testid="workbook-workspace"]')?.closest('[inert]')`);
  await newWorkbook(false); await paste("New workbook edit"); await inputAt("A1", "New workbook edit");
  await view.evaluate(`(async () => {await window.__releaseLifecycleOpen(); await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));})()`);
  await inputAt("A1", "New workbook edit"); await saved(); await saveCopy(5);
  expect(await view.evaluate(`window.__lifecycleDownloads[4].name`)).toBe("Untitled spreadsheet.msheet");
  expect(await view.evaluate(`!!document.querySelector('[role="alert"]')`)).toBe(false);
  await newWorkbook();
  await view.navigate(origin); await wait(`!!document.querySelector('[data-testid="workbook-grid"]')`);
  await saved(); await inputAt("A1", "");
  expect(await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => (button.textContent === 'Undo' || button.getAttribute('aria-label') === 'Undo')).disabled`)).toBe(true);
}
