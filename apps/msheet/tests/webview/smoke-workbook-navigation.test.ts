import {test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";
import {runMenuCommand} from "./workbook-test-controls";

test("replacement search, navigation and settings survive real browser focus and reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 980, height: 720, dataStore: "ephemeral"});
  const button = async (text: string, root = "document") => {
    await view.evaluate(`Array.from(${root}.querySelectorAll('button')).find(button => button.textContent.trim() === ${JSON.stringify(text)}).click()`);
  };
  const input = async (selector: string, value: string) => {
    await view.evaluate(`(() => {const input = document.querySelector(${JSON.stringify(selector)}); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(value)}); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  };
  const key = async (key: string, ctrlKey = false) => {
    await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: ${JSON.stringify(key)}, ctrlKey: ${ctrlKey}, bubbles: true, cancelable: true}))`);
  };
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`localStorage.setItem('msheet-ui-settings', JSON.stringify({displayLanguage: 'en'}))`);
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', 'old'); grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'old'`, "true");
    await key("h", true);
    await waitForExpression(view, `document.activeElement === document.querySelector('[data-testid="find-query-input"]')`, "true");
    await input('[data-testid="find-query-input"]', "old");
    await input('[data-testid="find-replacement-input"]', "new");
    await button("Replace all", "document.querySelector('[role=dialog]')");
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'new'`, "true");
    await key("Escape");
    await waitForExpression(view, `document.activeElement === document.querySelector('[data-testid="workbook-grid"]') && !document.querySelector('[role=dialog]')`, "true");
    await key("g", true);
    await waitForExpression(view, `document.activeElement?.tagName === 'INPUT' && !!document.querySelector('[role=dialog]')`, "true");
    await input('[role="dialog"] input[type="text"]', "C4");
    await button("OK", "document.querySelector('[role=dialog]')");
    await waitForExpression(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'C4'`, "true");
    if (await view.evaluate(`document.querySelector('[data-testid="workbook-formatting-toolbar"]').dataset.layoutMode !== 'full' && document.querySelector('[data-testid="workbook-command-toolbar-more"]').getAttribute('aria-expanded') !== 'true'`)) await view.click('[data-testid="workbook-command-toolbar-more"]');
    await runMenuCommand(view, "settings");
    await waitForExpression(view, `document.activeElement?.tagName === 'SELECT' && !!document.querySelector('[role=dialog]')`, "true");
    await view.evaluate(`(() => {const selects = document.querySelectorAll('[role="dialog"] select'); selects[0].value = 'fr-FR'; selects[0].dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await view.evaluate(`(() => {const select = document.querySelectorAll('[role="dialog"] select')[1]; select.value = 'fr'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await Bun.write(new URL('../../../../.tmp/workbook-settings-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`document.querySelector('[role="dialog"] button.bg-accent').click()`);
    await waitForExpression(view, `!document.querySelector('[role=dialog]') && JSON.parse(localStorage.getItem('msheet-ui-settings')).displayLanguage === 'fr' && document.activeElement === document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.textContent === 'Enregistré dans ce navigateur'`, "true");
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]') && !Array.from(document.querySelectorAll('button')).some(button => button.textContent === 'Settings')`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-navigation-browser.png', import.meta.url), await view.screenshot({format: "png"}));
  } catch (error) {await captureFailure(view, "workbook-navigation"); throw error;}
}, 30_000);

test("settings remain reachable in a short narrow window", async () => {
  await ensureWebviewTmpDir();
  // The compact settings form (11c) fits this window without scrolling; it must stay inside it with Apply visible.
  await using view = new Bun.WebView({width: 480, height: 600, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    if (await view.evaluate(`document.querySelector('[data-testid="workbook-formatting-toolbar"]').dataset.layoutMode !== 'full' && document.querySelector('[data-testid="workbook-command-toolbar-more"]').getAttribute('aria-expanded') !== 'true'`)) await view.click('[data-testid="workbook-command-toolbar-more"]');
    await runMenuCommand(view, "settings");
    await waitForExpression(view, `(() => {const dialog = document.querySelector('[role=dialog]'); if (!dialog) return false; const rect = dialog.getBoundingClientRect(); return rect.top >= 15 && rect.bottom <= innerHeight - 15;})()`, "true");
    await view.evaluate(`(() => {const dialog = document.querySelector('[role=dialog]'); dialog.scrollTop = dialog.scrollHeight;})()`);
    await waitForExpression(view, `(() => {const button = document.querySelector('[role=dialog] button.bg-accent'); const rect = button.getBoundingClientRect(); return rect.top >= 0 && rect.bottom <= innerHeight;})()`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-settings-small-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.click('[role=dialog] button.bg-accent');
    await waitForExpression(view, `!document.querySelector('[role=dialog]') && document.activeElement === document.querySelector('[data-testid="workbook-grid"]')`, "true");
  } catch (error) {await captureFailure(view, "workbook-settings-small"); throw error;}
}, 20_000);
