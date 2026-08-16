import { test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  origin,
  rightClickCell,
  setCellInputFromStore,
  setSelection,
  waitForExpression,
  waitForGridKeyboardClipboardReady,
  waitForGridLayoutReady,
} from "./harness";

async function pressPrimaryKey(view: Bun.WebView, key: string): Promise<void> {
  await waitForGridKeyboardClipboardReady(view);
  await view.evaluate(`(() => {
    const grid = document.querySelector('[data-testid="grid-root"]');
    if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
    grid.focus();
    const init = {
      key: ${JSON.stringify(key)},
      code: ${JSON.stringify(`Key${key.toUpperCase()}`)},
      ctrlKey: true,
      bubbles: true,
      cancelable: true,
    };
    grid.dispatchEvent(new KeyboardEvent('keydown', init));
    grid.dispatchEvent(new KeyboardEvent('keyup', init));
  })()`);
}

async function waitForCellInput(
  view: Bun.WebView,
  row: number,
  col: number,
  expected: string,
): Promise<void> {
  await waitForExpression(
    view,
    `(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const sheet = commands.getActiveSheet();
      return sheet.cells[${JSON.stringify(`${row},${col}`)}]?.input ?? '';
    })()`,
    expected,
  );
}

test("fills through real-browser shortcuts, menu dialog, and context menu", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        if (!(grid instanceof HTMLElement)) return 'false';
        grid.focus();
        const event = new KeyboardEvent('keydown', {
          key: 'r',
          code: 'KeyR',
          ctrlKey: true,
          bubbles: true,
          cancelable: true,
        });
        grid.dispatchEvent(event);
        return String(event.defaultPrevented);
      })()`,
      "true",
    );

    await setCellInputFromStore(view, 0, 0, "2");
    await setSelection(view, 0, 0, 2, 0);
    await pressPrimaryKey(view, "d");
    await waitForCellInput(view, 2, 0, "2");

    await setCellInputFromStore(view, 0, 1, "1");
    await setCellInputFromStore(view, 0, 2, "");
    await setCellInputFromStore(view, 0, 3, "");
    await setSelection(view, 0, 1, 0, 3);
    await view.evaluate(`(() => {
      const edit = Array.from(document.querySelectorAll('button[role="menuitem"]'))
        .find((button) => button.textContent?.trim() === 'Edit');
      if (!(edit instanceof HTMLButtonElement)) throw new Error('Missing Edit menu');
      edit.click();
    })()`);
    await view.click('[data-testid="app-menu-submenu-edit-fill"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-command-id="fill-series"]'))`,
      "true",
    );
    await view.click('[data-command-id="fill-series"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="fill-series-step"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const setInput = (testId, value) => {
        const input = document.querySelector('[data-testid="' + testId + '"]');
        if (!(input instanceof HTMLInputElement)) throw new Error('Missing ' + testId);
        const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set;
        setter?.call(input, value);
        input.dispatchEvent(new Event('input', { bubbles: true }));
      };
      setInput('fill-series-step', '2');
      setInput('fill-series-stop', '4');
    })()`);
    await view.click('button[type="submit"]');
    await waitForCellInput(view, 0, 2, "3");
    await waitForCellInput(view, 0, 3, "");

    await setCellInputFromStore(view, 4, 0, "Context");
    await setSelection(view, 4, 0, 6, 0);
    await rightClickCell(view, 5, 0);
    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('[data-testid="grid-context-menu-fill-down"]');
        return String(button instanceof HTMLButtonElement && !button.disabled);
      })()`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-fill-down"]');
    await waitForCellInput(view, 6, 0, "Context");

    await waitForExpression(
      view,
      `(() => {
        const data = JSON.parse(localStorage.getItem('msheet-data') ?? '{}');
        const sheet = data.sheets?.[data.sheetOrder?.[0]];
        return String(
          sheet?.cells?.['0,2']?.input === '3'
          && sheet?.cells?.['6,0']?.input === 'Context'
        );
      })()`,
      "true",
      7_000,
    );
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForCellInput(view, 0, 2, "3");
    await waitForCellInput(view, 6, 0, "Context");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-fill-commands-failure");
    throw new Error(
      `Bun WebView fill command test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 25_000);
