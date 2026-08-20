import { test } from "bun:test";
import {
  captureFailure,
  clickSettingsButton,
  ensureWebviewTmpDir,
  origin,
  pressKey,
  selectCellFromNameBox,
  waitForActiveCellLabel,
  waitForExpression,
  waitForFormulaBarValue,
} from "./harness";
import { clickButtonByLabel } from "./smoke-test-helpers";

test("shows semicolon autocomplete parameter previews in decimal-comma mode", async () => {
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
      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };

      data.decimalSeparator = ',';
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('textarea[aria-label="Formula bar"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('textarea[aria-label="Formula bar"]');
      if (!(input instanceof HTMLTextAreaElement)) {
        throw new Error('Missing formula bar');
      }

      input.focus();
    })()`);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );

    await view.type("=su");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const options = Array.from(document.querySelectorAll('[role="option"]'));
        const sum = options.find((option) => option.textContent?.includes('SUM'));
        if (!(sum instanceof HTMLElement)) return 'false';
        const text = sum.textContent ?? '';
        return String(
          text.includes('SUM')
          && text.includes('Function')
          && text.includes('number1; [number2]; ...'),
        );
      })()`,
      "true",
    );

    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "=SUM(",
    );
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        return help?.textContent ?? '';
      })()`,
      "SUM(number1; [number2]; ...)",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-localized-autocomplete-preview-failure");
    throw new Error(
      `Bun WebView decimal-comma autocomplete preview test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("redisplays saved formulas and signature help with semicolon separators in decimal-comma mode", async () => {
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
      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.decimalSeparator = ',';
      data.sheets[sheetId].cells['0,0'] = {
        input: '=SUM(B1,C1)',
        value: null,
      };
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForActiveCellLabel(view, "A1");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "=SUM(B1;C1)",
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await waitForFormulaBarValue(view, "=SUM(B1;C1)");
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        return help?.textContent ?? '';
      })()`,
      "SUM(number1; [number2]; ...)",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-localized-formula-surface-failure");
    throw new Error(
      `Bun WebView localized formula surface test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("uses semicolons as formula ref-insert triggers in decimal-comma mode", async () => {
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
      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.locale = 'fr-FR';
      data.decimalSeparator = ',';
      data.sheets[sheetId].cells['1,0'] = { input: '15', value: null };
      data.sheets[sheetId].cells['0,1'] = { input: '20', value: null };
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "A1",
    );
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("=SOMME(");

    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "=SOMME(A2",
    );

    await view.type(";");
    await pressKey(view, "ArrowRight");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "=SOMME(A2;B1",
    );

    await view.type(")");
    await pressKey(view, "Enter");

    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const cell = data.sheets?.[sheetId]?.cells?.['0,0'];
        if (!cell) return '';
        return JSON.stringify({
          input: cell.input,
          value: cell.value?.value ?? cell.value ?? null,
        });
      })()`,
      '{"input":"=SUM(A2,B1)","value":35}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-localized-ref-insert-failure");
    throw new Error(
      `Bun WebView localized ref insertion test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("pastes formula results as localized frozen values in decimal-comma mode", async () => {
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

      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.locale = 'fr-FR';
      data.decimalSeparator = ',';
      data.sheets[sheetId].cells['0,0'] = { input: '120000', value: null };
      data.sheets[sheetId].cells['1,0'] = {
        input: '=A1/1.3',
        value: null,
        format: { displayFormat: '#,##0.00' },
      };
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForActiveCellLabel(view, "A1");
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }
      grid.focus();
    })()`);
    await pressKey(view, "ArrowDown");
    await waitForActiveCellLabel(view, "A2");
    await view.evaluate(`(async () => {
      const { copy } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      copy();
    })()`);

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }
      grid.focus();
    })()`);
    await pressKey(view, "ArrowDown");
    await pressKey(view, "ArrowDown");
    await waitForActiveCellLabel(view, "A4");
    await clickButtonByLabel(view, "Paste special");
    await view.click('button[aria-label="Values"]');

    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const cell = sheetId ? data.sheets?.[sheetId]?.cells?.['3,0'] : null;
        return JSON.stringify({
          input: cell?.input ?? null,
          value: cell?.value?.value ?? null,
        });
      })()`,
      '{"input":"92307,69","value":92307.69}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-localized-paste-values-failure");
    throw new Error(
      `Bun WebView localized paste-values test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("updates locale from settings and localizes formula display", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForActiveCellLabel(view, "A1");

    await view.evaluate(`(() => {
      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.sheets[sheetId].cells['0,0'] = {
        input: '2/1/2024',
        value: null,
      };
      data.sheets[sheetId].cells['0,1'] = {
        input: '1.234,5',
        value: null,
      };
      data.sheets[sheetId].cells['0,2'] = {
        input: '=SUM(1,2)',
        value: null,
      };
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await clickSettingsButton(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Global settings"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const dialog = document.querySelector('[role="dialog"][aria-label="Global settings"]');
      if (!(dialog instanceof HTMLElement)) {
        throw new Error('Missing settings dialog');
      }

      const findControl = (labelText, selector) => {
        const label = Array.from(dialog.querySelectorAll('label'))
          .find((entry) => entry.textContent?.includes(labelText));
        const control = label?.querySelector(selector);
        if (!(control instanceof HTMLElement)) {
          throw new Error('Missing control for ' + labelText);
        }
        return control;
      };

      const locale = findControl('Locale', 'select');
      if (!(locale instanceof HTMLSelectElement)) {
        throw new Error('Locale control is not a select');
      }
      locale.value = 'fr-FR';
      locale.dispatchEvent(new Event('change', { bubbles: true }));

      const decimal = findControl('Decimal separator', 'input');
      if (!(decimal instanceof HTMLInputElement)) {
        throw new Error('Decimal separator control is not an input');
      }
      decimal.value = ',';
      decimal.dispatchEvent(new Event('input', { bubbles: true }));

      const thousands = findControl('Thousands separator', 'input');
      if (!(thousands instanceof HTMLInputElement)) {
        throw new Error('Thousands separator control is not an input');
      }
      thousands.value = '.';
      thousands.dispatchEvent(new Event('input', { bubbles: true }));

      const submit = Array.from(dialog.querySelectorAll('button'))
        .find((entry) => entry.textContent?.trim() === 'Apply');
      if (!(submit instanceof HTMLButtonElement)) {
        throw new Error('Missing settings submit button');
      }
      submit.click();
    })()`);

    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Global settings"]'))`,
      "false",
    );

    await selectCellFromNameBox(view, "C1");
    await waitForActiveCellLabel(view, "C1");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "=SOMME(1;2)",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const formulaCell = data.sheets?.[sheetId]?.cells?.['0,2'];
        return JSON.stringify({
          locale: data.locale ?? '',
          functionLanguage: data.functionLanguage ?? '',
          input: formulaCell?.input ?? '',
        });
      })()`,
      '{"locale":"fr-FR","functionLanguage":"","input":"=SUM(1,2)"}',
      6_000,
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-locale-settings-failure");
    throw new Error(
      `Bun WebView locale settings test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("allows splitting function language from spreadsheet locale in settings", async () => {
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
      const raw = localStorage.getItem('msheet-data');
      const data = raw
        ? JSON.parse(raw)
        : {
            sheets: {
              sheet_1: {
                id: 'sheet_1',
                name: 'Sheet1',
                cells: {},
                borderEdges: {},
                merges: {},
                columnWidths: {},
                rowHeights: {},
              },
            },
            sheetOrder: ['sheet_1'],
          };
      const sheetId = data.sheetOrder?.[0];
      if (!sheetId || !data.sheets?.[sheetId]) {
        throw new Error('Missing default sheet');
      }

      data.sheets[sheetId].cells['0,0'] = { input: '2/1/2024', value: null };
      data.sheets[sheetId].cells['0,1'] = { input: 'TRUE', value: null };
      data.sheets[sheetId].cells['0,2'] = { input: '=SUM(1,2)', value: null };
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await clickSettingsButton(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Global settings"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const dialog = document.querySelector('[role="dialog"][aria-label="Global settings"]');
      if (!(dialog instanceof HTMLElement)) {
        throw new Error('Missing settings dialog');
      }

      const findControl = (labelText, selector) => {
        const label = Array.from(dialog.querySelectorAll('label'))
          .find((entry) => entry.textContent?.includes(labelText));
        const control = label?.querySelector(selector);
        if (!(control instanceof HTMLElement)) {
          throw new Error('Missing control for ' + labelText);
        }
        return control;
      };

      const locale = findControl('Locale', 'select');
      if (!(locale instanceof HTMLSelectElement)) {
        throw new Error('Locale control is not a select');
      }
      locale.value = 'fr-FR';
      locale.dispatchEvent(new Event('change', { bubbles: true }));

      const functionLanguage = findControl('Function language', 'select');
      if (!(functionLanguage instanceof HTMLSelectElement)) {
        throw new Error('Function language control is not a select');
      }
      functionLanguage.value = 'en';
      functionLanguage.dispatchEvent(new Event('change', { bubbles: true }));

      const decimal = findControl('Decimal separator', 'input');
      if (!(decimal instanceof HTMLInputElement)) {
        throw new Error('Decimal separator control is not an input');
      }
      decimal.value = ',';
      decimal.dispatchEvent(new Event('input', { bubbles: true }));

      const thousands = findControl('Thousands separator', 'input');
      if (!(thousands instanceof HTMLInputElement)) {
        throw new Error('Thousands separator control is not an input');
      }
      thousands.value = '.';
      thousands.dispatchEvent(new Event('input', { bubbles: true }));

      const submit = Array.from(dialog.querySelectorAll('button'))
        .find((entry) => entry.textContent?.trim() === 'Apply');
      if (!(submit instanceof HTMLButtonElement)) {
        throw new Error('Missing settings submit button');
      }
      submit.click();
    })()`);

    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Global settings"]'))`,
      "false",
    );

    await selectCellFromNameBox(view, "B1");
    await waitForActiveCellLabel(view, "B1");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "TRUE",
    );

    await selectCellFromNameBox(view, "C1");
    await waitForActiveCellLabel(view, "C1");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('textarea[aria-label="Formula bar"]');
        return input instanceof HTMLTextAreaElement ? input.value : '';
      })()`,
      "=SUM(1;2)",
    );

    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const data = JSON.parse(raw);
        return JSON.stringify({
          locale: data.locale ?? '',
          functionLanguage: data.functionLanguage ?? '',
        });
      })()`,
      '{"locale":"fr-FR","functionLanguage":"en"}',
      6_000,
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-function-language-split-failure");
    throw new Error(
      `Bun WebView function language split test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("updates display language from settings and localizes toolbar chrome", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await clickSettingsButton(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="dialog"][aria-label="Global settings"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const dialog = document.querySelector('[role="dialog"]');
      if (!(dialog instanceof HTMLElement)) {
        throw new Error('Missing settings dialog');
      }

      const label = Array.from(dialog.querySelectorAll('label'))
        .find((entry) => entry.textContent?.includes('Display language'));
      const select = label?.querySelector('select');
      if (!(select instanceof HTMLSelectElement)) {
        throw new Error('Missing display language select');
      }

      select.value = 'fr';
      select.dispatchEvent(new Event('change', { bubbles: true }));

      const submit = Array.from(dialog.querySelectorAll('button'))
        .find((entry) => ['Apply', 'Appliquer'].includes(entry.textContent?.trim() ?? ''));
      if (!(submit instanceof HTMLButtonElement)) {
        throw new Error('Missing settings submit button');
      }
      submit.click();
    })()`);

    await waitForExpression(
      view,
      `String(document.querySelector('[role="menuitem"][aria-controls="app-menu-file"]')?.textContent?.trim() === 'Fichier')`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        return String(!!document.querySelector('button[aria-label^="Annuler"]'));
      })()`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-ui-settings');
        if (!raw) return '';
        const data = JSON.parse(raw);
        return JSON.stringify({ displayLanguage: data.displayLanguage ?? '' });
      })()`,
      '{"displayLanguage":"fr"}',
      6_000,
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-display-language-settings-failure");
    throw new Error(
      `Bun WebView display language settings test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
