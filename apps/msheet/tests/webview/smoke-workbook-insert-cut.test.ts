import {expect, test} from "bun:test";
import {origin, waitForExpression, ensureWebviewTmpDir, captureFailure} from "./harness";

test("cut insertion menus shift down and right with references, undo and saved reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1200, height: 850, dataStore: "ephemeral"});
  const formula = `document.querySelector('textarea[aria-label="Formula bar"]')?.value`;
  const goTo = async (reference: string) => {
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-formula-bar"] input'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(reference)});
      input.dispatchEvent(new Event('input', {bubbles: true}));
      input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
  };
  const paste = async (text: string) => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', ${JSON.stringify(text)});
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
  };
  const cut = async () => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      grid.dispatchEvent(new ClipboardEvent('cut', {bubbles: true, cancelable: true, clipboardData: new DataTransfer()}));})()`);
  };
  const openMenu = async () => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'ContextMenu', bubbles: true, cancelable: true}));})()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-context-menu"]')`, "true");
  };
  const history = async (redo: boolean) => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'z', ctrlKey: true, shiftKey: ${redo}, bubbles: true, cancelable: true}));})()`);
  };
  try {
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await paste("3\t=A1*2"); await waitForExpression(view, formula, "3");
    await goTo("E5"); await paste("lane"); await waitForExpression(view, formula, "lane");
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await goTo("A1:B1"); await cut(); await goTo("E5"); await openMenu();
    expect(await view.evaluate(`document.querySelector('[data-testid="workbook-context-insertCut.down"]')?.disabled`)).toBe(false);
    await captureFailure(view, "workbook-insert-cut-menu");
    await view.evaluate(`(async () => {
      const {IndexedDbPersistenceBackend} = await import('/src/browser-persistence/backend.ts');
      const save = IndexedDbPersistenceBackend.prototype.save;
      IndexedDbPersistenceBackend.prototype.save = async function() {
        IndexedDbPersistenceBackend.prototype.save = save;
        throw new Error('Simulated insert-cut storage failure');
      };
    })()`);
    await view.click('[data-testid="workbook-context-insertCut.down"]');
    await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
    await goTo("F5"); await waitForExpression(view, formula, "=E5*2");
    await goTo("E6"); await waitForExpression(view, formula, "lane");
    await waitForExpression(view, `Array.from(document.querySelectorAll('button')).some(button => button.textContent === 'Retry save')`, "true");
    await captureFailure(view, "workbook-insert-cut-save-error");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Retry save').click()`);
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    await goTo("F5"); await waitForExpression(view, formula, "=E5*2");
    await history(false); await goTo("B1"); await waitForExpression(view, formula, "=A1*2");
    await history(true); await goTo("F5"); await waitForExpression(view, formula, "=E5*2");
    await goTo("E6"); await cut(); await goTo("E5"); await openMenu();
    expect(await view.evaluate(`document.querySelector('[data-testid="workbook-context-insertCut.down"]')?.disabled`)).toBe(true);
    await view.click('[data-testid="workbook-context-insertCut.right"]');
    await waitForExpression(view, `document.activeElement?.getAttribute('data-testid')`, "workbook-grid");
    await goTo("G5"); await waitForExpression(view, formula, "=F5*2");
    await goTo("E5"); await waitForExpression(view, formula, "lane");
    await waitForExpression(view, `document.querySelector('[role="status"]')?.textContent === 'Saved locally'`, "true");
    expect(await view.evaluate(`document.querySelector('[role="alert"]') === null`)).toBe(true);
    await captureFailure(view, "workbook-insert-cut-result");
    await view.navigate(origin + "/?workbookRuntime=1");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await goTo("G5"); await waitForExpression(view, formula, "=F5*2");
    await goTo("E5"); await waitForExpression(view, formula, "lane");
  } catch (error) {await captureFailure(view, "workbook-insert-cut-failure"); throw error;}
}, 30000);
