import { test } from "bun:test";
import {
  captureFailure,
  clickCell,
  ensureWebviewTmpDir,
  origin,
  pressKey,
  waitForExpression,
  waitForGridLayoutReady,
} from "./harness";

test("loads the spreadsheet and handles basic real-browser interactions", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="sheet-tab"]').length)`,
      "1",
    );
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1",
    );
    await view.click('input[aria-label="Name box"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Name box",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('input[aria-label="Name box"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing name box input');
      }

      input.focus();
      input.value = '';
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await view.type("Sales");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "Sales",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const namedRange = data.namedRanges?.SALES;
        return namedRange ? JSON.stringify(namedRange) : '';
      })()`,
      '{"name":"Sales","sheetId":"sheet_1","start":{"row":0,"col":0},"end":{"row":0,"col":0}}',
    );
    await clickCell(view, 2, 2);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "C3",
    );
    await view.click('input[aria-label="Name box"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Name box",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('input[aria-label="Name box"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing name box input');
      }

      input.focus();
      input.value = '';
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await view.type("Sales");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "Sales",
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await view.type("42");
    await waitForExpression(
      view,
      `document.querySelector('textarea[aria-label="Formula bar"]')?.value ?? ''`,
      "42",
    );
    await view.click('button[title="Underline (Ctrl+U)"]');
    await view.click('button[title="Strikethrough"]');
    await view.click('button[title="Increase font size"]');
    await view.click('[data-testid="font-family-button"]');
    await view.click('button[aria-label="Font family option: Georgia"]');
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const format = data.sheets?.[sheetId]?.cells?.['0,0']?.format;
        return JSON.stringify({
          underline: !!format?.underline,
          strikethrough: !!format?.strikethrough,
          fontFamily: format?.fontFamily ?? null,
          fontSize: format?.fontSize ?? null,
        });
      })()`,
      '{"underline":true,"strikethrough":true,"fontFamily":"Georgia, serif","fontSize":14}',
    );

    await view.click('[data-testid="add-sheet-button"]');
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="sheet-tab"]').length)`,
      "2",
    );
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).some((tab) => tab.textContent?.trim() === 'Sheet2'))`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-smoke-failure");
    throw new Error(
      `Bun WebView smoke test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("finds and replaces cells in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
      localStorage.setItem('msheet-data', JSON.stringify({
        sheets: {
          sheet_1: {
            id: 'sheet_1',
            name: 'Sheet1',
            cells: {
              '0,0': { input: 'old', value: null },
              '0,1': { input: 'old', value: null },
              '0,2': { input: 'keep', value: null },
            },
            borderEdges: {},
            merges: {},
            columnWidths: {},
            rowHeights: {},
          },
        },
        sheetOrder: ['sheet_1'],
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForGridLayoutReady(view);

    await view.evaluate(`(() => {
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'f',
        ctrlKey: true,
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Find"]'))`,
      "true",
    );

    await view.click('[data-testid="find-query-input"]');
    await view.type("old");
    await view.evaluate(`(() => {
      const button = Array.from(document.querySelectorAll('button'))
        .find((entry) => entry.textContent?.trim() === 'Find All');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing Find All button');
      }
      button.click();
    })()`);
    await waitForExpression(
      view,
      `JSON.stringify(Array.from(document.querySelectorAll('[data-testid="find-results"] button'))
        .map((entry) => entry.textContent?.trim() ?? ''))`,
      '["Sheet1!A1old","Sheet1!B1old"]',
    );

    await view.evaluate(`(() => {
      const result = Array.from(document.querySelectorAll('[data-testid="find-results"] button'))
        .find((entry) => entry.textContent?.includes('B1'));
      if (!(result instanceof HTMLButtonElement)) {
        throw new Error('Missing B1 result');
      }
      result.click();
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "B1",
    );

    await view.evaluate(`(() => {
      const tab = Array.from(document.querySelectorAll('button'))
        .find((entry) => entry.textContent?.trim() === 'Replace');
      if (!(tab instanceof HTMLButtonElement)) {
        throw new Error('Missing Replace tab');
      }
      tab.click();
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Replace"]'))`,
      "true",
    );
    await view.click('[data-testid="find-replacement-input"]');
    await view.type("new");
    await view.evaluate(`(() => {
      const button = Array.from(document.querySelectorAll('button'))
        .find((entry) => entry.textContent?.trim() === 'Replace All');
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing Replace All button');
      }
      button.click();
    })()`);

    await waitForExpression(
      view,
      `String(document.body.textContent?.includes('2 replacement(s) made'))`,
      "true",
    );
    await waitForExpression(
      view,
      `JSON.stringify((() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return {};
        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const cells = data.sheets?.[sheetId]?.cells ?? {};
        return {
          A1: cells['0,0']?.input ?? null,
          B1: cells['0,1']?.input ?? null,
          C1: cells['0,2']?.input ?? null,
        };
      })())`,
      '{"A1":"new","B1":"new","C1":"keep"}',
      6_000,
    );

    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Replace"]'))`,
      "false",
    );
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-find-replace-failure");
    throw new Error(
      `Bun WebView Find/Replace test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
