import { test } from "bun:test";
import {
  captureFailure,
  clickCell,
  doubleClickCell,
  ensureWebviewTmpDir,
  origin,
  pressKey,
  waitForActiveCellLabel,
  waitForExpression,
  waitForFormulaBarValue,
} from "./harness";

test("commits formula-bar edits using exponentiation and postfix percent in a real browser", async () => {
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

    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await view.type("12");
    await waitForFormulaBarValue(view, "12");
    await pressKey(view, "Enter");
    await waitForActiveCellLabel(view, "A1");
    await waitForFormulaBarValue(view, "12");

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
      '{"input":"12","value":12}',
    );

    await clickCell(view, 0, 1);
    await waitForActiveCellLabel(view, "B1");
    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await view.type("=A1^2");
    await waitForFormulaBarValue(view, "=A1^2");
    await pressKey(view, "Enter");
    await waitForActiveCellLabel(view, "B1");
    await waitForFormulaBarValue(view, "=A1^2");

    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const cell = data.sheets?.[sheetId]?.cells?.['0,1'];
        if (!cell) return '';
        return JSON.stringify({
          input: cell.input,
          value: cell.value?.value ?? cell.value ?? null,
        });
      })()`,
      '{"input":"=A1^2","value":144}',
    );

    await clickCell(view, 0, 2);
    await waitForActiveCellLabel(view, "C1");
    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await view.type("=(A1+5)%");
    await waitForFormulaBarValue(view, "=(A1+5)%");
    await pressKey(view, "Enter");
    await waitForActiveCellLabel(view, "C1");
    await waitForFormulaBarValue(view, "=(A1+5)%");

    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const cell = data.sheets?.[sheetId]?.cells?.['0,2'];
        if (!cell) return '';
        const value = cell.value?.value ?? cell.value ?? null;
        return JSON.stringify({
          input: cell.input,
          value: typeof value === "number" ? Number(value.toFixed(6)) : value,
        });
      })()`,
      '{"input":"=(A1+5)%","value":0.17}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-formula-operators-failure");
    throw new Error(
      `Bun WebView formula operator smoke test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows in-cell autocomplete near the edited cell instead of the formula bar", async () => {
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
      `String(!!document.querySelector('[data-testid="grid-interaction-layer"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.focus();
    })()`);
    for (let index = 0; index < 10; index += 1) {
      await pressKey(view, "ArrowDown");
    }
    for (let index = 0; index < 5; index += 1) {
      await pressKey(view, "ArrowRight");
    }
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "F11",
    );

    await pressKey(view, "=");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );

    await view.type("su");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="formula-autocomplete-menu"]');
        return menu instanceof HTMLElement && menu.textContent?.includes('SUM') ? 'true' : 'false';
      })()`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="formula-autocomplete-menu"]');
        const editor = document.querySelector('textarea[aria-label="Cell editor"]');
        const formulaBar = document.querySelector('textarea[aria-label="Formula bar"]');
        if (
          !(menu instanceof HTMLElement)
          || !(editor instanceof HTMLTextAreaElement)
          || !(formulaBar instanceof HTMLTextAreaElement)
        ) {
          return '';
        }

        const menuRect = menu.getBoundingClientRect();
        const editorRect = editor.getBoundingClientRect();
        const formulaBarRect = formulaBar.getBoundingClientRect();
        return JSON.stringify({
          nearEditor:
            Math.abs(menuRect.left - editorRect.left) <= 24
            && menuRect.top >= (editorRect.bottom - 2)
            && menuRect.top <= (editorRect.bottom + 16),
          awayFromFormulaBar: menuRect.top > (formulaBarRect.bottom + 120),
        });
      })()`,
      '{"nearEditor":true,"awayFromFormulaBar":true}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-autocomplete-anchor-failure");
    throw new Error(
      `Bun WebView autocomplete positioning test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("supports arrow navigation and escape dismissal in the autocomplete menu", async () => {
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
      `String(!!document.querySelector('[data-testid="grid-root"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.focus();
    })()`);

    await pressKey(view, "=");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );

    await view.type("su");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const option = document.querySelector('[data-testid="formula-autocomplete-option-0"]');
        return option?.getAttribute('aria-selected') ?? '';
      })()`,
      "true",
    );

    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `(() => {
        const option = document.querySelector('[data-testid="formula-autocomplete-option-1"]');
        return option?.getAttribute('aria-selected') ?? '';
      })()`,
      "true",
    );

    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `(() => {
        const option = document.querySelector('[data-testid="formula-autocomplete-option-2"]');
        return option?.getAttribute('aria-selected') ?? '';
      })()`,
      "true",
    );

    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "false",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-autocomplete-keyboard-failure");
    throw new Error(
      `Bun WebView autocomplete keyboard test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("snaps the narrowed autocomplete results to the matching entry", async () => {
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
      `String(!!document.querySelector('[data-testid="grid-root"]'))`,
      "true",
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

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.focus();
    })()`);
    for (let index = 0; index < 28; index += 1) {
      await pressKey(view, "ArrowDown");
    }
    await pressKey(view, "ArrowRight");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "B29",
    );

    await pressKey(view, "=");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );

    await view.type("sum(s");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "true",
    );

    await view.type("a");
    await waitForExpression(
      view,
      `(() => {
        const options = Array.from(document.querySelectorAll('[data-testid^="formula-autocomplete-option-"]'));
        const selected = options.find((option) => option.getAttribute('aria-selected') === 'true');
        const label = selected?.querySelector('.font-medium')?.textContent ?? '';
        return JSON.stringify({
          count: options.length,
          label,
        });
      })()`,
      '{"count":1,"label":"Sales"}',
    );
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="formula-autocomplete-menu"]');
        const editor = document.querySelector('textarea[aria-label="Cell editor"]');
        if (!(menu instanceof HTMLElement) || !(editor instanceof HTMLTextAreaElement)) {
          return '';
        }

        const menuRect = menu.getBoundingClientRect();
        const editorRect = editor.getBoundingClientRect();
        return JSON.stringify({
          aboveEditor: menuRect.bottom <= (editorRect.top + 8),
          snappedToEditor: Math.abs(menuRect.bottom - editorRect.top) <= 8,
        });
      })()`,
      '{"aboveEditor":true,"snappedToEditor":true}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-autocomplete-narrowing-failure");
    throw new Error(
      `Bun WebView autocomplete narrowing test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows localized function signature help and highlights the active argument", async () => {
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

    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );

    await view.type("=sum(");
    await waitForFormulaBarValue(view, "=sum(");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-signature-help"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        const active = help?.querySelector('[aria-current="true"]');
        return JSON.stringify({
          text: help?.textContent ?? '',
          active: active?.textContent ?? '',
        });
      })()`,
      '{"text":"SUM(number1, [number2], ...)","active":"number1"}',
    );

    await view.type("1,");
    await waitForFormulaBarValue(view, "=sum(1,");
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        const active = help?.querySelector('[aria-current="true"]');
        return JSON.stringify({
          text: help?.textContent ?? '',
          active: active?.textContent ?? '',
        });
      })()`,
      '{"text":"SUM(number1, [number2], ...)","active":"number2"}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-signature-help-failure");
    throw new Error(
      `Bun WebView signature help test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows signature help when double-click editing an existing formula and keeps autocomplete hidden on caret moves", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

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
    await view.type("HT");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const namedRange = data.namedRanges?.HT;
        return namedRange ? JSON.stringify(namedRange) : '';
      })()`,
      '{"name":"HT","sheetId":"sheet_1","start":{"row":0,"col":0},"end":{"row":0,"col":0}}',
    );

    await clickCell(view, 0, 1);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "B1",
    );
    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await view.type('=IF(HT>100, "gt 100", "lt 100")');
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';

        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        return data.sheets?.[sheetId]?.cells?.['0,1']?.input ?? '';
      })()`,
      '=IF(HT>100, "gt 100", "lt 100")',
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Formula bar",
    );
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        return help?.textContent ?? '';
      })()`,
      "IF(logical_test, value_if_true, [value_if_false])",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "false",
    );
    await pressKey(view, "Escape");

    await doubleClickCell(view, 0, 1);
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        return help?.textContent ?? '';
      })()`,
      "IF(logical_test, value_if_true, [value_if_false])",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "false",
    );

    await view.evaluate(`(() => {
      const editor = document.querySelector('textarea[aria-label="Cell editor"]');
      if (!(editor instanceof HTMLTextAreaElement)) {
        throw new Error('Missing cell editor');
      }

      const target = editor.value.indexOf('HT') + 1;
      editor.focus();
      editor.setSelectionRange(target, target);
      editor.dispatchEvent(new KeyboardEvent('keyup', {
        key: 'ArrowLeft',
        code: 'ArrowLeft',
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const help = document.querySelector('[data-testid="formula-signature-help"]');
        return help?.textContent ?? '';
      })()`,
      "IF(logical_test, value_if_true, [value_if_false])",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="formula-autocomplete-menu"]'))`,
      "false",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-existing-formula-editing-failure");
    throw new Error(
      `Bun WebView existing formula editing test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps arrow-based formula ref insertion moving after hitting a named cell", async () => {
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
      `String(!!document.querySelector('[data-testid="grid-interaction-layer"]'))`,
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

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.focus();
    })()`);
    await pressKey(view, "ArrowDown");
    await pressKey(view, "ArrowRight");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "B2",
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
    await view.type("Revenue");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "Revenue",
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.focus();
    })()`);
    await pressKey(view, "ArrowDown");
    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "B4",
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.focus();
    })()`);

    await pressKey(view, "=");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );

    await pressKey(view, "ArrowUp");
    await waitForExpression(
      view,
      `document.querySelector('textarea[aria-label="Cell editor"]')?.value ?? ''`,
      "=B3",
    );

    await pressKey(view, "ArrowUp");
    await waitForExpression(
      view,
      `document.querySelector('textarea[aria-label="Cell editor"]')?.value ?? ''`,
      "=Revenue",
    );

    await pressKey(view, "ArrowUp");
    await waitForExpression(
      view,
      `document.querySelector('textarea[aria-label="Cell editor"]')?.value ?? ''`,
      "=B1",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-named-ref-arrow-failure");
    throw new Error(
      `Bun WebView named-ref arrow test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
