import { test } from "bun:test";
import { captureFailure, COL_HEADER_HEIGHT, clickCell, ensureWebviewTmpDir, navigateEnglishSpreadsheet, pressKey, rightClickCell, ROW_HEADER_WIDTH, setCellInputFromStore, setSelection, waitForExpression, waitForGridLayoutReady } from "./harness";
import {
  clickButtonByLabel,
  clickButtonByText,
  clickByTestId,
  clickToolbarCommand,
  setSelectValueByTestId,
  setTextInputByTestId,
} from "./smoke-test-helpers";

test("dispatches the shared command registry from application menus and finder", async () => {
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
      `String(document.querySelectorAll('[data-testid="app-menu-bar"] > div > [role="menuitem"]').length)`,
      "6",
    );

    await view.click('[role="menuitem"][aria-controls="app-menu-insert"]');
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-menu-category="insert"]');
        const command = menu?.querySelector('[data-command-id="create-table"]');
        const rect = menu?.getBoundingClientRect();
        return String(
          command instanceof HTMLButtonElement
          && rect
          && rect.left >= 0
          && rect.right <= innerWidth
          && rect.top >= 0
          && rect.bottom <= innerHeight
        );
      })()`,
      "true",
    );
    await view.click('[data-menu-category="insert"] [data-command-id="create-table"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Create Table",
    );
    await pressKey(view, "Escape");

    await clickButtonByLabel(view, "Search commands (Alt+/)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "command-finder-input",
    );
    await view.type("create table");
    await waitForExpression(
      view,
      `document.querySelector('[role="option"][data-command-id="create-table"]')?.textContent?.includes('Create Table') ?? false`,
      "true",
    );
    await view.click('[role="option"][data-command-id="create-table"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Create Table",
    );
    await pressKey(view, "Escape");

    await view.click('[role="menuitem"][aria-controls="app-menu-insert"]');
    await view.click('[data-testid="app-menu-submenu-insert-rows"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-menu-category="insert"] [data-command-id="insert-rows-above"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await pressKey(view, "Escape");

    await rightClickCell(view, 0, 0);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="grid-context-menu"] [data-command-id="insert-rows-above"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await pressKey(view, "Escape");

    await clickButtonByLabel(view, "Search commands (Alt+/)");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "command-finder-input",
    );
    await view.type("insert rows above");
    await waitForExpression(
      view,
      `String(document.querySelector('[role="option"][data-command-id="insert-rows-above"]') instanceof HTMLButtonElement)`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-application-menu-failure");
    throw new Error(
      `Application menu WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("toggles and persists worksheet gridline visibility in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  const hasBodyGridlinePixels = `(() => {
    const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
    if (!(canvas instanceof HTMLCanvasElement)) return 'missing';
    const ctx = canvas.getContext('2d');
    const rect = canvas.getBoundingClientRect();
    if (!ctx || rect.width <= 0 || rect.height <= 0) return 'missing';
    const scaleX = canvas.width / rect.width;
    const scaleY = canvas.height / rect.height;
    const left = Math.ceil((${ROW_HEADER_WIDTH} + 2) * scaleX);
    const top = Math.ceil((${COL_HEADER_HEIGHT} + 2) * scaleY);
    const width = Math.max(1, canvas.width - left - Math.ceil(20 * scaleX));
    const height = Math.max(1, canvas.height - top - Math.ceil(20 * scaleY));
    const data = ctx.getImageData(left, top, width, height).data;
    let count = 0;
    for (let index = 0; index < data.length; index += 4) {
      if (data[index] === 229 && data[index + 1] === 231 && data[index + 2] === 235) {
        count += 1;
      }
    }
    return String(count > 100);
  })()`;

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await waitForExpression(view, hasBodyGridlinePixels, "true");

    await view.click('[role="menuitem"][aria-controls="app-menu-view"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="menu"][aria-label="View"]'))`,
      "true",
    );
    await view.click('[data-testid="app-menu-submenu-view-show"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-menu-category="view"] [data-command-id="view-gridlines"]')?.getAttribute('aria-checked') ?? ''`,
      "true",
    );
    await view.click('[data-menu-category="view"] [data-command-id="view-gridlines"]');

    await waitForExpression(view, hasBodyGridlinePixels, "false");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return 'false';
        const data = JSON.parse(raw);
        return String(data.sheets?.[data.sheetOrder?.[0]]?.showGridlines === false);
      })()`,
      "true",
    );

    await view.click('[role="menuitem"][aria-controls="app-menu-view"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="menu"][aria-label="View"]'))`,
      "true",
    );
    await view.click('[data-testid="app-menu-submenu-view-show"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-menu-category="view"] [data-command-id="view-gridlines"]')?.getAttribute('aria-checked') ?? ''`,
      "false",
    );
    await pressKey(view, "Escape");
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `String(!document.querySelector('[role="menu"][aria-label="View"]'))`,
      "true",
    );
    await clickToolbarCommand(view, "view-gridlines");
    await waitForExpression(view, hasBodyGridlinePixels, "true");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return 'false';
        const data = JSON.parse(raw);
        return String(data.sheets?.[data.sheetOrder?.[0]]?.showGridlines === true);
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-gridline-visibility-failure");
    throw new Error(
      `Worksheet gridline visibility WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("applies and uses a literal-list data validation rule in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setSelection(view, 0, 0, 0, 0);

    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-menu-category="data"] [data-command-id="data-validation"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Data validation",
    );

    await view.evaluate(`(() => {
      const textarea = document.querySelector('[data-testid="data-validation-values-input"]');
      if (!(textarea instanceof HTMLTextAreaElement)) {
        throw new Error('Missing validation values input');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value');
      descriptor?.set?.call(textarea, 'North\\nSouth');
      textarea.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await setSelectValueByTestId(view, "data-validation-invalid-behavior", "warn");
    await setTextInputByTestId(view, "data-validation-input-message", "Choose North or South");
    await setTextInputByTestId(view, "data-validation-error-message", "Pick a region");
    await clickButtonByText(view, "Apply");

    await waitForExpression(
      view,
      `String(!document.querySelector('[role="dialog"][aria-label="Data validation"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = runtime.getSpreadsheetRuntime();
        const rule = engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 });
        return JSON.stringify({
          error: rule?.errorMessage?.message ?? '',
          values: rule?.condition.kind === 'list' ? rule.condition.values : [],
        });
      })()`,
      JSON.stringify({ error: "Pick a region", values: ["North", "South"] }),
    );

    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-dropdown-button"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-input-help"]')?.textContent?.trim() ?? '')`,
      "Choose North or South",
    );

    await view.evaluate(`(async () => {
      const { session } = await import('/src/store/spreadsheet-runtime.ts');
      session.editor.startEditing('West');
      return String(session.editor.commitEdit());
    })()`);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-feedback-message"]')?.textContent?.trim() ?? '')`,
      "Pick a region",
    );

    await view.click('[data-testid="data-validation-dropdown-button"]');
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid^="data-validation-option-"]').length)`,
      "2",
    );
    await view.click('[data-testid="data-validation-option-1"]');
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = runtime.getSpreadsheetRuntime();
        return engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '';
      })()`,
      "South",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-data-validation-failure");
    throw new Error(
      `Data validation WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("pastes data validation without replacing cell content in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { engine, session } = runtime.getSpreadsheetRuntime();
      const sheetId = session.getState().activeSheetId;
      engine.setCellInput(sheetId, 0, 0, 'Allowed');
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        source: { kind: 'literal', values: ['Allowed'] },
        invalidBehavior: 'reject',
        allowBlank: false,
      });
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.clipboard.copy();
      engine.setCellInput(sheetId, 2, 2, 'Keep');
      session.selection.setActiveCell({ row: 2, col: 2 });
    })()`);

    await clickButtonByLabel(view, "Paste special");
    await waitForExpression(
      view,
      `String(document.querySelector('[role="menuitem"][aria-label="Validation"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await view.click('[role="menuitem"][aria-label="Validation"]');

    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine, session } = runtime.getSpreadsheetRuntime();
        const sheetId = session.getState().activeSheetId;
        const cell = engine.getCellData(sheetId, 2, 2);
        const rule = engine.getDataValidationRule(sheetId, { row: 2, col: 2 });
        return JSON.stringify({
          input: cell?.input ?? '',
          values: rule?.condition.kind === 'list' ? rule.condition.source.values : [],
        });
      })()`,
      JSON.stringify({ input: "Keep", values: ["Allowed"] }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-data-validation-paste-special-failure");
    throw new Error(
      `Data validation Paste Special WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("transposes, skips blanks, calculates, persists, and restores Paste Special in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 760,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
      const { engine, session } = runtime;
      const sheetId = session.getState().activeSheetId;
      engine.setCellInput(sheetId, 0, 0, '2');
      session.selection.setRange({ row: 0, col: 0 }, { row: 1, col: 0 });
      session.clipboard.copy();
      engine.setCellInput(sheetId, 3, 3, '10');
      engine.setCellInput(sheetId, 3, 4, 'Keep');
      session.selection.setActiveCell({ row: 3, col: 3 });
    })()`);

    await clickButtonByText(view, "Edit");
    await view.click('[data-testid="app-menu-submenu-edit-paste-special"]');
    await view.click(
      '[data-testid="app-menu-submenu-edit-paste-special-menu"] [data-command-id="paste-special"]',
    );
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"] h2')?.textContent?.trim() ?? ''`,
      "Paste special",
    );
    await view.click('[data-testid="paste-special-operation-add"]');
    await view.click('[data-testid="paste-special-skip-blanks"]');
    await view.click('[data-testid="paste-special-transpose"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.textContent?.includes('Copy A1:A2 to D4:E4') ?? false`,
      "true",
    );
    await view.click('[data-testid="paste-special-apply"]');

    const resultExpression = `(async () => {
      const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
      const { engine, session } = runtime;
      const sheetId = session.getState().activeSheetId;
      const raw = localStorage.getItem('msheet-data');
      const persisted = raw ? JSON.parse(raw) : null;
      return JSON.stringify({
        first: engine.getCellData(sheetId, 3, 3)?.input ?? '',
        second: engine.getCellData(sheetId, 3, 4)?.input ?? '',
        persistedFirst: persisted?.sheets?.[sheetId]?.cells?.['3,3']?.input ?? '',
        selection: (() => {
          const range = session.getState().selection.ranges[0];
          return range
            ? [range.start.row, range.start.col, range.end.row, range.end.col].join(',')
            : '';
        })(),
      });
    })()`;
    await waitForExpression(
      view,
      resultExpression,
      JSON.stringify({
        first: "12",
        second: "Keep",
        persistedFirst: "12",
        selection: "3,3,3,4",
      }),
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
        const { engine, session } = runtime;
        const sheetId = session.getState().activeSheetId;
        return JSON.stringify({
          first: engine.getCellData(sheetId, 3, 3)?.input ?? '',
          second: engine.getCellData(sheetId, 3, 4)?.input ?? '',
        });
      })()`,
      JSON.stringify({ first: "10", second: "Keep" }),
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) throw new Error('Missing grid root');
      grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'z', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true,
      }));
    })()`);
    await waitForExpression(view, resultExpression, JSON.stringify({
      first: "12",
      second: "Keep",
      persistedFirst: "12",
      selection: "3,3,3,4",
    }));
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-paste-special-failure");
    throw new Error(
      `Paste Special WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("paints formatting once through a pointer and persists it in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1280,
    height: 760,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
      const { engine, session } = runtime;
      const sheetId = session.getState().activeSheetId;
      engine.setCellInput(sheetId, 0, 0, 'Source A');
      engine.setCellInput(sheetId, 0, 1, 'Source B');
      session.selection.setActiveCell({ row: 0, col: 0 });
      session.toolbar.formatSelectedCells({ bold: true, displayFormat: '#,##0.00' });
      session.selection.setActiveCell({ row: 0, col: 1 });
      session.toolbar.formatSelectedCells({ bgColor: '#ffee88', italic: true });
      session.toolbar.applyBorderPreset('top');
      session.conditionalFormats.addRule(
        { type: 'formula', formula: '=A1>0' },
        { textColor: '#aa0000' },
      );
      session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
      for (let row = 3; row <= 4; row += 1) {
        for (let col = 3; col <= 6; col += 1) {
          engine.setCellInput(sheetId, row, col, 'Keep ' + row + ',' + col);
        }
      }
      engine.setCellInput(sheetId, 3, 4, '=D4&" kept"');
    })()`);

    await clickButtonByLabel(view, "Format Painter");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        return JSON.stringify({
          active: runtime.session.formatPainter.getReadModel().active,
          cursor: canvas instanceof HTMLCanvasElement ? canvas.style.cursor : '',
          pointerMode: runtime.interaction.getState().pointerMode,
          domMode: canvas?.getAttribute('data-format-painter-active') ?? '',
        });
      })()`,
      JSON.stringify({
        active: true,
        cursor: "copy",
        pointerMode: "formatPainter",
        domMode: "true",
      }),
    );

    await clickCell(view, 3, 3);

    const resultExpression = `(async () => {
      const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
      const { engine, session, interaction } = runtime;
      const sheetId = session.getState().activeSheetId;
      const raw = localStorage.getItem('msheet-data');
      const persisted = raw ? JSON.parse(raw) : null;
      const targetRules = (engine.getSheet(sheetId)?.conditionalFormats ?? [])
        .filter((rule) => rule.ranges.some((range) => range.start.row >= 3));
      return JSON.stringify({
        active: session.formatPainter.getReadModel().active,
        firstFormat: (() => {
          const format = engine.getCellData(sheetId, 3, 3)?.format;
          return [format?.bold ?? null, format?.displayFormat ?? null];
        })(),
        firstInput: engine.getCellData(sheetId, 3, 3)?.input ?? '',
        formulaFormat: (() => {
          const format = engine.getCellData(sheetId, 3, 4)?.format;
          return [format?.bgColor ?? null, format?.italic ?? null];
        })(),
        formulaInput: engine.getCellData(sheetId, 3, 4)?.input ?? '',
        persistedFormat: (() => {
          const format = persisted?.sheets?.[sheetId]?.cells?.['3,3']?.format;
          return [format?.bold ?? null, format?.displayFormat ?? null];
        })(),
        pointerMode: interaction.getState().pointerMode,
        ruleFormulas: targetRules
          .map((rule) => rule.condition.type === 'formula' ? rule.condition.formula : '')
          .filter(Boolean)
          .sort(),
      });
    })()`;
    const paintedResult = JSON.stringify({
      active: false,
      firstFormat: [true, "#,##0.00"],
      firstInput: "Keep 3,3",
      formulaFormat: ["#ffee88", true],
      formulaInput: '=D4&" kept"',
      persistedFormat: [true, "#,##0.00"],
      pointerMode: "idle",
      ruleFormulas: ["=D4>0"],
    });
    await waitForExpression(view, resultExpression, paintedResult);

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
        const { engine, session } = runtime;
        const sheetId = session.getState().activeSheetId;
        return JSON.stringify({
          format: engine.getCellData(sheetId, 3, 3)?.format ?? null,
          input: engine.getCellData(sheetId, 3, 3)?.input ?? '',
          targetRules: (engine.getSheet(sheetId)?.conditionalFormats ?? [])
            .filter((rule) => rule.ranges.some((range) => range.start.row >= 3)).length,
        });
      })()`,
      JSON.stringify({ format: null, input: "Keep 3,3", targetRules: 0 }),
    );

    await view.evaluate(`(async () => {
      const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
      runtime.session.selection.setRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    })()`);
    await clickButtonByLabel(view, "Format Painter");
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = (await import('/src/store/spreadsheet-runtime.ts')).getSpreadsheetRuntime();
        return JSON.stringify({
          active: runtime.session.formatPainter.getReadModel().active,
          pointerMode: runtime.interaction.getState().pointerMode,
        });
      })()`,
      JSON.stringify({ active: false, pointerMode: "idle" }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-format-painter-failure");
    throw new Error(
      `Format Painter WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("applies and toggles a checkbox data validation rule in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setSelection(view, 0, 0, 0, 0);

    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Data validation",
    );
    await setSelectValueByTestId(view, "data-validation-source-kind", "checkbox");
    await clickButtonByText(view, "Apply");

    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const rule = engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 });
        return JSON.stringify({
          condition: rule?.condition.kind ?? null,
          presentation: rule?.presentation?.kind ?? null,
        });
      })()`,
      JSON.stringify({ condition: "boolean", presentation: "checkbox" }),
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="data-validation-checkbox-0-0"]')?.getAttribute('aria-label') ?? ''`,
      "Checkbox: Unchecked (blank value)",
    );

    await view.click('[data-testid="data-validation-checkbox-0-0"]');
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        return JSON.stringify({
          input: engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '',
          checked: document.querySelector('[data-testid="data-validation-checkbox-0-0"]')?.getAttribute('aria-checked') ?? '',
        });
      })()`,
      JSON.stringify({ input: "TRUE", checked: "true" }),
    );

    await view.evaluate(`document.querySelector('[data-testid="grid-root"]')?.focus()`);
    await pressKey(view, " ");
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        return JSON.stringify({
          input: engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '',
          checked: document.querySelector('[data-testid="data-validation-checkbox-0-0"]')?.getAttribute('aria-checked') ?? '',
        });
      })()`,
      JSON.stringify({ input: "FALSE", checked: "false" }),
    );

    await view.evaluate(`(async () => {
      const { undo } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      undo();
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        return engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '';
      })()`,
      "TRUE",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-checkbox-validation-failure");
    throw new Error(
      `Checkbox data validation WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("enforces locale-aware numeric validation in editor and formula bar in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(async () => {
      const commands = await import('/src/test-utils/spreadsheet-test-commands.ts');
      commands.setSettings({
        locale: 'fr-FR',
        decimalSeparator: ',',
        thousandsSeparator: ' ',
      });
      commands.setSelection({ row: 0, col: 0 }, { row: 2, col: 0 });
    })()`);

    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Data validation",
    );
    await setSelectValueByTestId(view, "data-validation-source-kind", "decimal");
    await setSelectValueByTestId(view, "data-validation-numeric-operator", "between");
    await setTextInputByTestId(view, "data-validation-numeric-operand", "1,5");
    await setTextInputByTestId(view, "data-validation-numeric-operand-2", "2,5");
    await clickButtonByText(view, "Apply");

    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const rule = engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 });
        const raw = localStorage.getItem('msheet-data');
        const persisted = raw ? JSON.parse(raw) : null;
        const persistedRule = persisted?.sheets?.[session.getState().activeSheetId]?.dataValidationRules?.[0];
        return JSON.stringify({ condition: rule?.condition ?? null, persisted: persistedRule?.condition ?? null });
      })()`,
      JSON.stringify({
        condition: {
          kind: "number",
          mode: "decimal",
          operator: "between",
          operand: { kind: "literal", value: 1.5 },
          operand2: { kind: "literal", value: 2.5 },
        },
        persisted: {
          kind: "number",
          mode: "decimal",
          operator: "between",
          operand: { kind: "literal", value: 1.5 },
          operand2: { kind: "literal", value: 2.5 },
        },
      }),
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("3,5");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="cell-editor-validation-error"]')?.textContent?.trim() ?? ''`,
      "Enter a number that meets the validation rule.",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('textarea[aria-label="Formula bar"]');
      if (!(input instanceof HTMLTextAreaElement)) throw new Error('Missing formula bar');
      const descriptor = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value');
      descriptor?.set?.call(input, '2');
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        return engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '';
      })()`,
      "2",
    );

    await setSelection(view, 1, 0, 1, 0);
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("=1+1");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        return engine.getCellData(session.getState().activeSheetId, 1, 0)?.input ?? '';
      })()`,
      "=1+1",
    );

    await setSelection(view, 2, 0, 2, 0);
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("=1/2");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="cell-editor-validation-error"]') instanceof HTMLElement)`,
      "true",
    );
    await view.evaluate(`(async () => {
      const display = await import('/src/store/display-language-model.ts');
      display.setDisplayLanguage('fr');
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="cell-editor-validation-error"]')?.textContent?.trim() ?? ''`,
      "Saisissez un nombre qui respecte la règle de validation.",
    );
    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "grid-root",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-numeric-validation-failure");
    throw new Error(
      `Numeric data validation WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("configures and enforces text-length validation with calculated text in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setSelection(view, 0, 0, 0, 0);

    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Data validation",
    );
    await setSelectValueByTestId(view, "data-validation-source-kind", "textLength");
    await setSelectValueByTestId(view, "data-validation-numeric-operator", "between");
    await setTextInputByTestId(view, "data-validation-numeric-operand", "2");
    await setTextInputByTestId(view, "data-validation-numeric-operand-2", "4");
    await clickButtonByText(view, "Apply");

    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const rule = engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 });
        const raw = localStorage.getItem('msheet-data');
        const persisted = raw ? JSON.parse(raw) : null;
        const persistedRule = persisted?.sheets?.[session.getState().activeSheetId]?.dataValidationRules?.[0];
        return JSON.stringify({ condition: rule?.condition ?? null, persisted: persistedRule?.condition ?? null });
      })()`,
      JSON.stringify({
        condition: {
          kind: "number",
          mode: "textLength",
          operator: "between",
          operand: { kind: "literal", value: 2 },
          operand2: { kind: "literal", value: 4 },
        },
        persisted: {
          kind: "number",
          mode: "textLength",
          operator: "between",
          operand: { kind: "literal", value: 2 },
          operand2: { kind: "literal", value: 4 },
        },
      }),
    );

    await view.click('textarea[aria-label="Formula bar"]');
    await view.type('="abc"');
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const cell = engine.getCellData(session.getState().activeSheetId, 0, 0);
        return JSON.stringify({ input: cell?.input ?? '', value: cell?.value ?? null });
      })()`,
      JSON.stringify({ input: '="abc"', value: "abc" }),
    );

    await setSelection(view, 0, 0, 0, 0);
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type('="a"');
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="cell-editor-validation-error"]')?.textContent?.trim() ?? ''`,
      "Enter text with a valid length.",
    );
    await view.evaluate(`(async () => {
      const display = await import('/src/store/display-language-model.ts');
      display.setDisplayLanguage('fr');
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="cell-editor-validation-error"]')?.textContent?.trim() ?? ''`,
      "Saisissez un texte dont la longueur respecte la règle de validation.",
    );
    await pressKey(view, "Escape");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-text-length-validation-failure");
    throw new Error(
      `Text-length validation WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("configures and enforces custom-formula validation in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setSelection(view, 0, 0, 2, 0);

    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Data validation",
    );
    await setSelectValueByTestId(view, "data-validation-source-kind", "customFormula");
    await view.click('[data-testid="data-validation-custom-formula-pick"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-custom-formula"]')?.getAttribute('data-picking') ?? '')`,
      "true",
    );
    await setSelection(view, 0, 0, 0, 0);
    await view.evaluate(`document.body.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }))`);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-custom-formula"]')?.getAttribute('data-picking') ?? '')`,
      "true",
    );
    await clickByTestId(view, "data-validation-custom-formula-done");
    await waitForExpression(
      view,
      `JSON.stringify({
        formula: document.querySelector('[data-testid="data-validation-custom-formula"]')?.value ?? '',
        picking: document.querySelector('[data-testid="data-validation-custom-formula"]')?.getAttribute('data-picking') ?? '',
        target: document.querySelector('[data-testid="active-cell-label"]')?.value ?? '',
      })`,
      JSON.stringify({ formula: "=A1", picking: "false", target: "A1:A3" }),
    );
    await setTextInputByTestId(view, "data-validation-custom-formula", "=AND(A1>0,A1<10)");
    await view.click('[data-testid="data-validation-allow-blank"]');
    await clickButtonByText(view, "Apply");

    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const sheetId = session.getState().activeSheetId;
        const rule = engine.getDataValidationRule(sheetId, { row: 2, col: 0 });
        const raw = localStorage.getItem('msheet-data');
        const persisted = raw ? JSON.parse(raw) : null;
        const persistedRule = persisted?.sheets?.[sheetId]?.dataValidationRules?.[0];
        return JSON.stringify({
          condition: rule?.condition ?? null,
          allowBlank: rule?.allowBlank ?? null,
          persisted: persistedRule?.condition ?? null,
        });
      })()`,
      JSON.stringify({
        condition: {
          kind: "customFormula",
          formula: "=AND(A1>0,A1<10)",
          formulaAnchor: { row: 0, col: 0 },
        },
        allowBlank: false,
        persisted: {
          kind: "customFormula",
          formula: "=AND(A1>0,A1<10)",
          formulaAnchor: { row: 0, col: 0 },
        },
      }),
    );

    await setSelection(view, 0, 0, 0, 0);
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("5");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        return engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '';
      })()`,
      "5",
    );

    await setSelection(view, 1, 0, 1, 0);
    await view.click('textarea[aria-label="Formula bar"]');
    await view.type("10");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="cell-editor-validation-error"]')?.textContent?.trim() ?? ''`,
      "Enter a value that satisfies the custom formula.",
    );
    await view.evaluate(`(async () => {
      const display = await import('/src/store/display-language-model.ts');
      display.setDisplayLanguage('fr');
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="cell-editor-validation-error"]')?.textContent?.trim() ?? ''`,
      "Saisissez une valeur qui respecte la formule personnalisée.",
    );
    await pressKey(view, "Escape");

    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const sheetId = session.getState().activeSheetId;
        session.selection.setActiveCell({ row: 2, col: 0 });
        const paste = session.clipboard.pasteText('-1');
        session.selection.setActiveCell({ row: 0, col: 0 });
        const clear = session.toolbar.clearSelection();
        return JSON.stringify({
          pasteOk: paste.ok,
          pasteCode: paste.ok ? '' : paste.error.code,
          clearOk: clear.ok,
          clearCode: clear.ok ? '' : clear.error.code,
          retained: engine.getCellData(sheetId, 0, 0)?.input ?? '',
        });
      })()`,
      JSON.stringify({
        pasteOk: false,
        pasteCode: "dataValidation",
        clearOk: false,
        clearCode: "dataValidation",
        retained: "5",
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-custom-formula-validation-failure");
    throw new Error(
      `Custom-formula validation WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("picks a data-validation source range from the grid in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setSelection(view, 0, 0, 0, 0);

    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Data validation",
    );
    await setSelectValueByTestId(view, "data-validation-source-kind", "range");
    await view.click('[data-testid="data-validation-source-range-pick"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-source-range"]')?.getAttribute('data-picking') ?? '')`,
      "true",
    );

    await setSelection(view, 0, 4, 1, 4);
    await view.evaluate(`document.body.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }))`);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-source-range"]')?.getAttribute('data-picking') ?? '')`,
      "true",
    );
    await clickByTestId(view, "data-validation-source-range-done");
    await waitForExpression(
      view,
      `JSON.stringify({
        range: document.querySelector('[data-testid="data-validation-source-range"]')?.value ?? '',
        picking: document.querySelector('[data-testid="data-validation-source-range"]')?.getAttribute('data-picking') ?? '',
        target: document.querySelector('[data-testid="active-cell-label"]')?.value ?? '',
      })`,
      JSON.stringify({ range: "E1:E2", picking: "false", target: "A1" }),
    );

    await clickButtonByText(view, "Apply");
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
        const rule = engine.getDataValidationRule(session.getState().activeSheetId, { row: 0, col: 0 });
        return JSON.stringify({
          source: rule?.condition.kind === 'list' && rule.condition.source.kind === 'range'
            ? {
                kind: rule.condition.source.kind,
                sheetId: rule.condition.source.sheetId,
                start: {
                  row: rule.condition.source.range.start.row,
                  col: rule.condition.source.range.start.col,
                },
                end: {
                  row: rule.condition.source.range.end.row,
                  col: rule.condition.source.range.end.col,
                },
              }
            : null,
          target: session.getState().selection.activeCell,
        });
      })()`,
      JSON.stringify({
        source: {
          kind: "range",
          sheetId: "sheet_1",
          start: { row: 0, col: 4 },
          end: { row: 1, col: 4 },
        },
        target: { row: 0, col: 0 },
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-data-validation-range-picker-failure");
    throw new Error(
      `Data validation range-picker WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps range and named-range validation dropdowns live in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 4, "Open");
    await setCellInputFromStore(view, 1, 4, "Closed");
    await view.evaluate(`(async () => {
      const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
      const sheetId = session.getState().activeSheetId;
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        source: {
          kind: 'range',
          sheetId,
          range: { start: { row: 0, col: 4 }, end: { row: 1, col: 4 } },
        },
      });
    })()`);
    await setSelection(view, 0, 0, 0, 0);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-dropdown-button"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await view.click('[data-testid="data-validation-dropdown-button"]');
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid^="data-validation-option-"]')).map((entry) => entry.textContent?.trim()).join('|'))`,
      "Open|Closed",
    );
    await view.evaluate(`document.body.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }))`);
    await setCellInputFromStore(view, 0, 4, "In progress");
    await view.click('[data-testid="data-validation-dropdown-button"]');
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid^="data-validation-option-"]')).map((entry) => entry.textContent?.trim()).join('|'))`,
      "In progress|Closed",
    );
    await view.evaluate(`document.body.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }))`);

    await view.evaluate(`(async () => {
      const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
      const sheetId = session.getState().activeSheetId;
      engine.defineNamedRange('BrowserStatuses', {
        sheetId,
        start: { row: 0, col: 4 },
        end: { row: 1, col: 4 },
      });
      engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
        source: { kind: 'namedRange', name: 'BrowserStatuses' },
      });
    })()`);
    await setSelection(view, 1, 0, 1, 0);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="active-cell-label"]')?.value ?? ''`,
      "A2",
    );
    await view.click('[data-testid="data-validation-dropdown-button"]');
    const namedDiagnostic = await view.evaluate(`(async () => {
      const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then((module) => module.getSpreadsheetRuntime());
      const sheetId = session.getState().activeSheetId;
      const rule = engine.getDataValidationRule(sheetId, { row: 1, col: 0 });
      const dropdown = session.dataValidation.getDropdownReadModel(sheetId, { row: 1, col: 0 });
      return JSON.stringify({
        active: session.getState().selection.activeCell,
        rule: rule?.condition.source ?? null,
        namedRange: engine.getNamedRange('BrowserStatuses') ?? null,
        dropdown: dropdown ? { options: dropdown.options.map((option) => option.value), sourceError: dropdown.sourceError ?? null } : null,
      });
    })()`);
    if (!namedDiagnostic.includes('"options":["In progress","Closed"]')) {
      throw new Error(`Named source diagnostic: ${namedDiagnostic}`);
    }
    await waitForExpression(
      view,
      `String(Array.from(document.querySelectorAll('[data-testid^="data-validation-option-"]')).map((entry) => entry.textContent?.trim()).join('|'))`,
      "In progress|Closed",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-data-validation-source-failure");
    throw new Error(
      `Data validation source WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
