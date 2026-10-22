import {expect, test} from "bun:test";
import {origin, waitForExpression, captureFailure, ensureWebviewTmpDir} from "./harness";
import {runMenuCommand, waitForMenuCommandEnabled} from "./workbook-test-controls";
test("replacement hyperlinks edit, follow, undo, remove and persist", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1200, height: 850, dataStore: "ephemeral"});
  const click = async (id: string) => {await view.evaluate(`document.querySelector('[data-testid="${id}"]').click()`);};
  const input = async (id: string, value: string) => {await view.evaluate(`(() => {const node = document.querySelector('[data-testid="${id}"]'); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(node, ${JSON.stringify(value)}); node.dispatchEvent(new Event('input', {bubbles: true}));})()`);};
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await runMenuCommand(view, "insert-hyperlink");
    await waitForExpression(view, `!!document.querySelector('[data-testid="hyperlink-dialog"]')`, "true");
    await input("hyperlink-target", "javascript:alert(1)");
    expect(await view.evaluate(`document.querySelector('[data-testid="hyperlink-save"]').disabled`)).toBe(true);
    await input("hyperlink-target", "example.com");
    await input("hyperlink-display-text", "Visit site");
    await Bun.write(new URL('../../../../.tmp/workbook-hyperlink-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await click("hyperlink-save");
    await waitForExpression(view, `!document.querySelector('[role="dialog"]') && document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Visit site'`, "true");
    await view.evaluate(`(() => {window.__openedLinks = []; window.open = (...args) => {window.__openedLinks.push(args); return null;};})()`);
    await runMenuCommand(view, "activate-hyperlink");
    expect(await view.evaluate(`window.__openedLinks`)).toEqual([["https://example.com/", "_blank", "noopener,noreferrer"]]);
    await runMenuCommand(view, "insert-hyperlink");
    await waitForExpression(view, `!!document.querySelector('[data-testid="hyperlink-dialog"]')`, "true");
    await view.evaluate(`(() => {const node = document.querySelector('[data-testid="hyperlink-target-kind"]'); node.value = 'range'; node.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await input("hyperlink-target", "C4"); await click("hyperlink-save");
    await waitForExpression(view, `!document.querySelector('[role="dialog"]')`, "true");
    await runMenuCommand(view, "activate-hyperlink");
    await waitForExpression(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'C4'`, "true");
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await view.navigate(origin + "/");
    // Reload restores the local working position: following the range link left the active cell on C4.
    await waitForExpression(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'C4'`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]');
      for (const key of ['ArrowLeft', 'ArrowLeft', 'ArrowUp', 'ArrowUp', 'ArrowUp']) grid.dispatchEvent(new KeyboardEvent('keydown', {key, bubbles: true, cancelable: true}));})()`);
    await waitForExpression(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'A1' && document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Visit site'`, "true");
    await runMenuCommand(view, "insert-hyperlink");
    await waitForExpression(view, `document.querySelector('[data-testid="hyperlink-target"]')?.value === 'C4'`, "true");
    await click("hyperlink-remove");
    await waitForExpression(view, `!document.querySelector('[role="dialog"]')`, "true");
    await waitForMenuCommandEnabled(view, "activate-hyperlink", false);
    expect(await view.evaluate(`document.querySelector('textarea[aria-label="Formula bar"]').value`)).toBe("Visit site");
    await view.click('button[aria-label="Undo"]');
    await waitForMenuCommandEnabled(view, "activate-hyperlink", true);
    expect(await view.evaluate(`performance.getEntriesByType('resource').filter(entry => entry.name.includes('/store/spreadsheet-store')).length`)).toBe(0);
  } catch (error) {await captureFailure(view, "workbook-hyperlink"); throw error;}
}, 60_000);

test("replacement cell menus open the hyperlink dialog and trim literal text", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1200, height: 850, dataStore: "ephemeral"});
  const openMenu = async () => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'ContextMenu', bubbles: true, cancelable: true}));})()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-context-menu"]')`, "true");
  };
  const clickMenu = async (id: string) => {
    const selector = `[data-testid="workbook-context-${id}"]`;
    await view.evaluate(`document.querySelector('${selector}').scrollIntoView({block:'nearest'})`);
    expect(await view.evaluate(`(() => {const item=document.querySelector('${selector}'), rect=item.getBoundingClientRect(), menu=item.closest('[role="menu"]').getBoundingClientRect();
      return !item.disabled && rect.top>=menu.top && rect.bottom<=menu.bottom;})()`)).toBe(true);
    await view.click(selector);
  };
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await openMenu(); await clickMenu('hyperlink.insert');
    await waitForExpression(view, `!!document.querySelector('[data-testid="hyperlink-dialog"]')`, "true");
    expect(await view.evaluate(`document.querySelector('[data-testid="hyperlink-dialog"]').contains(document.activeElement)`)).toBe(true);
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="hyperlink-target"]');
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'https://example.com'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await view.click('[data-testid="hyperlink-save"]');
    await waitForExpression(view, `!document.querySelector('[data-testid="hyperlink-dialog"]')`, "true");
    await view.evaluate(`(() => {window.__menuOpenedLinks = []; window.open = (...args) => {window.__menuOpenedLinks.push(args); return null;};})()`);
    await openMenu(); await clickMenu('hyperlink.open');
    expect(await view.evaluate(`window.__menuOpenedLinks`)).toEqual([["https://example.com/", "_blank", "noopener,noreferrer"]]);
    await openMenu(); await clickMenu('hyperlink.remove');
    await waitForMenuCommandEnabled(view, "activate-hyperlink", false);
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); const clipboardData = new DataTransfer();
      clipboardData.setData('text/plain', '  tea   house  '); grid.dispatchEvent(new ClipboardEvent('paste', {clipboardData, bubbles: true, cancelable: true}));})()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value`, "  tea   house  ");
    await openMenu(); await clickMenu('trimWhitespace');
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value`, "tea house");
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await captureFailure(view, "workbook-context-cleanup");
    await view.navigate(origin + "/");
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value`, "tea house");
    expect(await view.evaluate(`document.querySelector('[role="alert"]') === null`)).toBe(true);
  } catch (error) {await captureFailure(view, "workbook-context-cleanup-failure"); throw error;}
}, 30_000);
