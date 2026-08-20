import { expect, test } from "bun:test";
import { captureFailure, clickCell, ensureWebviewTmpDir, navigateEnglishSpreadsheet, origin, pressKey, rightClickCell, setCellInputFromStore, setSelection, waitForExpression, waitForFormulaBarValue, waitForGridKeyboardClipboardReady, waitForGridLayoutReady } from "./harness";
import {
  clickButtonByLabel,
  clickButtonByText,
  clickToolbarCommand,
} from "./smoke-test-helpers";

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
    await clickToolbarCommand(view, "format-strikethrough");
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
}, 40_000);

test("keeps the shift-arrow selection focus in view", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 800,
    height: 420,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await waitForGridKeyboardClipboardReady(view);

    await view.evaluate(`(async () => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }
      grid.focus();
      for (let index = 0; index < 30; index += 1) {
        const init = {
          key: 'ArrowDown',
          code: 'ArrowDown',
          shiftKey: true,
          repeat: index > 0,
          bubbles: true,
          cancelable: true,
        };
        grid.dispatchEvent(new KeyboardEvent('keydown', init));
        grid.dispatchEvent(new KeyboardEvent('keyup', init));
        await new Promise(requestAnimationFrame);
      }
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const session = binding.getSpreadsheetSessionRuntimeBinding().session;
        const state = session.getState();
        return JSON.stringify({
          active: state.selection.activeCell,
          end: state.selection.ranges.at(-1)?.end ?? null,
          focus: session.selection.getFocusCell(),
        });
      })()`,
      JSON.stringify({
        active: { row: 0, col: 0 },
        end: { row: 30, col: 0 },
        focus: { row: 30, col: 0 },
      }),
    );
    await view.evaluate(`new Promise((resolve) => {
      requestAnimationFrame(() => requestAnimationFrame(resolve));
    })`);

    await clickCell(view, 0, 0);
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const row = binding.getSpreadsheetSessionRuntimeBinding()
          .session.getState().selection.activeCell.row;
        return String(row > 0);
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-shift-arrow-scroll-failure",
    );
    throw new Error(
      `Shift-arrow scroll WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("previews, edits, commits, persists, and localizes AutoSum suggestions", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 760,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "10");
    await setCellInputFromStore(view, 1, 0, "20");
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      commands.setActiveCell({ row: 2, col: 0 });
    })()`);

    await view.click('button[aria-label="AutoSum options"]');
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="toolbar-formula-suggestion-menu"]');
        if (!(menu instanceof HTMLElement)) return '';
        const rect = menu.getBoundingClientRect();
        const active = document.activeElement;
        return JSON.stringify({
          active: active instanceof HTMLElement ? active.textContent?.trim() ?? '' : '',
          fitsLeft: rect.left >= 8,
          fitsRight: rect.right <= window.innerWidth - 8,
        });
      })()`,
      '{"active":"AutoSumAlt+=","fitsLeft":true,"fitsRight":true}',
    );
    await pressKey(view, "End");
    await waitForExpression(
      view,
      `document.activeElement?.textContent?.trim() ?? ''`,
      "Max",
    );
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `JSON.stringify({
        menuClosed: !document.querySelector('[data-testid="toolbar-formula-suggestion-menu"]'),
        triggerFocused: document.activeElement?.getAttribute('aria-label') === 'AutoSum options',
      })`,
      '{"menuClosed":true,"triggerFocused":true}',
    );

    await view.click('[data-command-id="formula-suggestion-sum"]');
    await waitForFormulaBarValue(view, "=SUM(A1:A2)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );
    await waitForExpression(
      view,
      `(async () => {
        const binding = await import('/src/store/spreadsheet-session-runtime-binding.ts');
        const { session } = binding.getSpreadsheetSessionRuntimeBinding();
        const sheetId = session.getState().activeSheetId;
        return String(binding.getSpreadsheetSessionRuntimeBinding().session
          && !session.formulaSuggestions.getSuggestion('sum').enabled
          && !((await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime()
            .engine.createPersistedState().sheets[sheetId]?.cells?.['2,0']));
      })()`,
      "true",
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await view.evaluate(`(() => {
      const input = document.querySelector('textarea[aria-label="Formula bar"]');
      if (!(input instanceof HTMLTextAreaElement)) throw new Error('Missing formula bar');
      const value = '=AVERAGE(A1:A2)';
      const descriptor = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value');
      descriptor?.set?.call(input, value);
      input.setSelectionRange(value.length, value.length);
      input.dispatchEvent(new InputEvent('input', {
        bubbles: true,
        cancelable: true,
        inputType: 'insertText',
        data: value,
      }));
    })()`);
    await waitForFormulaBarValue(view, "=AVERAGE(A1:A2)");
    await pressKey(view, "Enter");

    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        const cell = runtime.engine.getCellData(sheetId, 2, 0);
        return JSON.stringify({
          input: cell?.input ?? '',
          value: cell?.value?.value ?? cell?.value ?? null,
        });
      })()`,
      '{"input":"=AVERAGE(A1:A2)","value":15}',
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        return data.sheets?.[sheetId]?.cells?.['2,0']?.input ?? '';
      })()`,
      "=AVERAGE(A1:A2)",
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        return String(!runtime.engine.getCellData(sheetId, 2, 0));
      })()`,
      "true",
    );
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        return runtime.engine.getCellData(sheetId, 2, 0)?.input ?? '';
      })()`,
      "=AVERAGE(A1:A2)",
    );

    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      commands.setSettings({ locale: 'fr-FR', functionLanguage: 'fr' });
      commands.setActiveCell({ row: 3, col: 0 });
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: '≠', code: 'Equal', altKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForFormulaBarValue(view, "=SOMME(A1:A3)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('aria-label') ?? ''`,
      "Cell editor",
    );
    await pressKey(view, "Escape");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-autosum-suggestion-failure");
    throw new Error(
      `AutoSum suggestion WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("inserts and deletes cells through dialogs and the context menu with persisted history", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 760,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "10");
    await setCellInputFromStore(view, 1, 0, "20");
    await setCellInputFromStore(view, 0, 2, "=A1");
    await setSelection(view, 0, 0, 0, 0);

    await clickButtonByText(view, "Insert");
    await view.click('[data-testid="app-menu-submenu-insert-cells"]');
    await view.click('[data-command-id="insert-cells"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"] h2')?.textContent?.trim() ?? ''`,
      "Insert cells",
    );
    await waitForExpression(
      view,
      `JSON.stringify(Array.from(document.querySelectorAll(
        '[role="dialog"] input[type="radio"]',
      )).map((input) => input.closest('label')?.textContent?.trim() ?? ''))`,
      '["Shift cells right","Shift cells down","Entire row","Entire column"]',
    );
    await view.click('input[type="radio"][value="down"]');
    await view.click('[role="dialog"] button[type="submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        const formula = runtime.engine.getCellData(sheetId, 0, 2)?.input ?? '';
        const moved = runtime.engine.getCellData(sheetId, 1, 0)?.input ?? '';
        const blank = !runtime.engine.getCellData(sheetId, 0, 0);
        const raw = localStorage.getItem('msheet-data');
        const persisted = raw ? JSON.parse(raw) : null;
        const persistedMoved = persisted?.sheets?.[sheetId]?.cells?.['1,0']?.input ?? '';
        return JSON.stringify({ blank, formula, moved, persistedMoved });
      })()`,
      '{"blank":true,"formula":"=A2","moved":"10","persistedMoved":"10"}',
    );

    await rightClickCell(view, 0, 0);
    await view.click('[data-testid="grid-context-menu-delete-cells-up"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        const first = runtime.engine.getCellData(sheetId, 0, 0)?.input ?? '';
        const second = runtime.engine.getCellData(sheetId, 1, 0)?.input ?? '';
        const formula = runtime.engine.getCellData(sheetId, 0, 2)?.input ?? '';
        const raw = localStorage.getItem('msheet-data');
        const persisted = raw ? JSON.parse(raw) : null;
        const persistedFirst = persisted?.sheets?.[sheetId]?.cells?.['0,0']?.input ?? '';
        return JSON.stringify({ first, formula, persistedFirst, second });
      })()`,
      '{"first":"10","formula":"=A1","persistedFirst":"10","second":"20"}',
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        return JSON.stringify({
          blank: !runtime.engine.getCellData(sheetId, 0, 0),
          moved: runtime.engine.getCellData(sheetId, 1, 0)?.input ?? '',
        });
      })()`,
      '{"blank":true,"moved":"10"}',
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        return JSON.stringify({
          first: runtime.engine.getCellData(sheetId, 0, 0)?.input ?? '',
          formula: runtime.engine.getCellData(sheetId, 0, 2)?.input ?? '',
          second: runtime.engine.getCellData(sheetId, 1, 0)?.input ?? '',
        });
      })()`,
      '{"first":"10","formula":"=A1","second":"20"}',
    );

    await setSelection(view, 0, 0, 1, 0);
    await clickButtonByText(view, "Insert");
    await view.click('[data-testid="app-menu-submenu-insert-cells"]');
    await view.click('[data-command-id="insert-cells"]');
    await view.click('input[type="radio"][value="entireRow"]');
    await view.click('[role="dialog"] button[type="submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        const raw = localStorage.getItem('msheet-data');
        const persisted = raw ? JSON.parse(raw) : null;
        const selection = runtime.session.getState().selection.ranges[0];
        return JSON.stringify({
          firstBlank: !runtime.engine.getCellData(sheetId, 0, 0),
          secondBlank: !runtime.engine.getCellData(sheetId, 1, 0),
          movedFirst: runtime.engine.getCellData(sheetId, 2, 0)?.input ?? '',
          movedFormula: runtime.engine.getCellData(sheetId, 2, 2)?.input ?? '',
          movedSecond: runtime.engine.getCellData(sheetId, 3, 0)?.input ?? '',
          persistedFirst: persisted?.sheets?.[sheetId]?.cells?.['2,0']?.input ?? '',
          selection: selection
            ? [
              selection.start.row,
              selection.start.col,
              selection.end.row,
              selection.end.col,
            ].join(',')
            : '',
        });
      })()`,
      '{"firstBlank":true,"secondBlank":true,"movedFirst":"10","movedFormula":"=A3","movedSecond":"20","persistedFirst":"10","selection":"0,0,1,0"}',
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const sheetId = runtime.session.getState().activeSheetId;
        return JSON.stringify({
          first: runtime.engine.getCellData(sheetId, 0, 0)?.input ?? '',
          formula: runtime.engine.getCellData(sheetId, 0, 2)?.input ?? '',
          second: runtime.engine.getCellData(sheetId, 1, 0)?.input ?? '',
        });
      })()`,
      '{"first":"10","formula":"=A1","second":"20"}',
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-cell-shift-failure");
    throw new Error(
      `Cell shift WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("disables insert and delete cell entry points inside a generated PivotTable", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 760,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    const source = [
      ["Region", "Units", "Sales"],
      ["East", "2", "20"],
      ["West", "3", "30"],
    ];
    for (let row = 0; row < source.length; row += 1) {
      for (let col = 0; col < source[row]!.length; col += 1) {
        await setCellInputFromStore(view, row, col, source[row]![col]!);
      }
    }
    await setSelection(view, 0, 0, 2, 2);
    await view.evaluate(`(async () => {
      const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
      const created = runtime.session.pivotTables.createFromSelection(undefined, {
        initialFieldPlacement: 'automatic',
      });
      if (!created.ok) throw new Error('Expected PivotTable creation to succeed');
      runtime.session.sheets.setActiveSheet(created.pivotTable.sheetId);
      const region = runtime.engine.getPivotTableResultState(created.pivotTable.id)?.region;
      if (!region) throw new Error('Expected a generated PivotTable region');
      runtime.session.selection.setActiveCell({
        row: region.range.start.row + 1,
        col: region.range.start.col + 1,
      });
    })()`);
    await waitForGridLayoutReady(view);

    await clickButtonByText(view, "Insert");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="menu"][aria-label="Insert"]'))`,
      "true",
    );
    await view.click('[data-testid="app-menu-submenu-insert-cells"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-command-id="insert-cells"]') instanceof HTMLButtonElement
        && document.querySelector('[data-command-id="insert-cells"]').disabled)`,
      "true",
    );
    await pressKey(view, "Escape");
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `String(!document.querySelector('#app-menu-insert'))`,
      "true",
    );
    await view.click('[role="menuitem"][aria-controls="app-menu-edit"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('#app-menu-edit'))`,
      "true",
    );
    await view.click('[data-testid="app-menu-submenu-edit-delete"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="app-menu-submenu-edit-delete-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const insertDialog = runtime.session.structural.getInsertCellsDialogReadModel();
        const deleteDialog = runtime.session.structural.getDeleteCellsDialogReadModel();
        const deleteCommand = document.querySelector('[data-command-id="delete-cells"]');
        return JSON.stringify({
          deleteDialogEnabled: deleteDialog.enabled,
          deleteOptionsEnabled: deleteDialog.options.some((option) => option.enabled),
          editDeleteDisabled: deleteCommand instanceof HTMLButtonElement
            ? deleteCommand.disabled
            : null,
          insertDialogEnabled: insertDialog.enabled,
          insertOptionsEnabled: insertDialog.options.some((option) => option.enabled),
        });
      })()`,
      '{"deleteDialogEnabled":false,"deleteOptionsEnabled":false,"editDeleteDisabled":true,"insertDialogEnabled":false,"insertOptionsEnabled":false}',
    );

    await pressKey(view, "Escape");
    await clickButtonByLabel(view, "Search commands (Alt+/)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "command-finder-input",
    );
    await view.type("insert cells");
    await waitForExpression(
      view,
      `String(document.querySelector('[role="option"][data-command-id="insert-cells"]') instanceof HTMLButtonElement
        && document.querySelector('[role="option"][data-command-id="insert-cells"]').disabled)`,
      "true",
    );
    await pressKey(view, "Escape");
    await clickButtonByLabel(view, "Search commands (Alt+/)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "command-finder-input",
    );
    await view.type("delete cells");
    await waitForExpression(
      view,
      `String(document.querySelector('[role="option"][data-command-id="delete-cells"]') instanceof HTMLButtonElement
        && document.querySelector('[role="option"][data-command-id="delete-cells"]').disabled)`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-pivot-cell-shift-availability-failure",
    );
    throw new Error(
      `PivotTable cell-shift availability WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("publishes held-arrow navigation throughout the key-repeat run", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 800,
    height: 420,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await waitForGridKeyboardClipboardReady(view);

    const result = JSON.parse(await view.evaluate(`(async () => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      const label = document.querySelector('[data-testid="active-cell-label"]');
      if (!(grid instanceof HTMLElement) || !(label instanceof HTMLInputElement)) {
        throw new Error('Missing grid or active-cell label');
      }

      grid.focus();
      const observedLabels = new Set([label.value]);
      let monitoring = true;
      const monitor = () => {
        observedLabels.add(label.value);
        if (monitoring) requestAnimationFrame(monitor);
      };
      requestAnimationFrame(monitor);

      for (let index = 0; index < 12; index += 1) {
        const init = {
          key: 'ArrowDown',
          code: 'ArrowDown',
          repeat: index > 0,
          bubbles: true,
          cancelable: true,
        };
        grid.dispatchEvent(new KeyboardEvent('keydown', init));
        grid.dispatchEvent(new KeyboardEvent('keyup', init));
        await new Promise((resolve) => setTimeout(resolve, 30));
      }
      await new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)));
      monitoring = false;
      observedLabels.add(label.value);
      return JSON.stringify({
        distinctLabels: observedLabels.size,
        finalLabel: label.value,
      });
    })()`));

    expect(result).toEqual({
      distinctLabels: expect.any(Number),
      finalLabel: "A13",
    });
    expect(result.distinctLabels).toBeGreaterThanOrEqual(6);
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-held-arrow-navigation-failure",
    );
    throw new Error(
      `Held-arrow navigation WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("polishes global spreadsheet navigation in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    await clickButtonByLabel(view, "Search commands (Alt+/)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "command-finder-input",
    );
    await view.type("zoom in");
    await waitForExpression(
      view,
      `document.querySelector('[role="option"]')?.textContent?.includes('Zoom in') ?? false`,
      "true",
    );
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('button')).find((button) => button.getAttribute('aria-label') === 'Reset zoom to 100%')?.textContent?.trim() ?? ''`,
      "110%",
    );
    await waitForExpression(
      view,
      `(() => {
        const layer = document.querySelector('[data-testid="grid-interaction-layer"]');
        return layer instanceof HTMLElement
          ? layer.style.top
          : '';
      })()`,
      "26.4px",
    );

    await clickButtonByLabel(view, "Expand formula bar");
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="formula-bar"]')?.getBoundingClientRect().height ?? 0)`,
      "96",
    );

    await clickButtonByLabel(view, "Find");
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-modal') ?? ''`,
      "false",
    );
    await clickCell(view, 1, 1);
    await waitForExpression(
      view,
      `(() => {
        const input = document.querySelector('[data-testid="active-cell-label"]');
        return input instanceof HTMLInputElement ? input.value : '';
      })()`,
      "B2",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[role="dialog"]')?.getAttribute('aria-modal') === 'false')`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-global-polish-failure");
    throw new Error(
      `Global polish WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
