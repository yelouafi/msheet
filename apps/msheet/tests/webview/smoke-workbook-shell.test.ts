import { test } from "bun:test";
import { captureFailure, COL_HEADER_HEIGHT, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, ensureWebviewTmpDir, navigateEnglishSpreadsheet, origin, pressKey, rightClickRowHeader, ROW_HEADER_WIDTH, setCellInputFromStore, setSelection, waitForExpression, waitForGridLayoutReady } from "./harness";
import {
  clickButtonByLabel,
  clickButtonByText,
  clickCheckboxByTestId,
  setSelectValueByTestId,
  setTextInputByTestId,
} from "./smoke-test-helpers";

test("keeps a configurable status summary visible on a narrow viewport", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 480,
    height: 720,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "10");
    await setCellInputFromStore(view, 1, 0, "20");
    await setSelection(view, 0, 0, 1, 0);

    await waitForExpression(
      view,
      `document.querySelector('[data-testid="status-primary-summary"]')?.textContent?.trim() ?? ''`,
      "Sum: 30",
    );
    await waitForExpression(
      view,
      `(() => {
        const primary = document.querySelector('[data-testid="status-primary-summary"]');
        const secondary = document.querySelector('[data-status-summary="countNonBlank"]');
        return String(
          primary instanceof HTMLElement
          && primary.getBoundingClientRect().width > 0
          && secondary instanceof HTMLElement
          && secondary.getBoundingClientRect().width === 0
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="status-primary-summary"]');
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="status-calculation-picker"] [role="menuitemradio"]').length)`,
      "6",
    );
    await view.click('[role="menuitemradio"][aria-label="Maximum: 20"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="status-primary-summary"]')?.textContent?.trim() ?? ''`,
      "Maximum: 20",
    );
    await waitForExpression(
      view,
      `JSON.parse(localStorage.getItem('msheet-status-bar-preferences') ?? '{}').primarySummary ?? ''`,
      "maximum",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-status-summary-failure");
    throw new Error(
      `Status summary WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("polishes workbook chrome, inspectors, chart hierarchy, and feedback", async () => {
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
      `document.querySelector('[data-testid="workbook-save-state"]')?.textContent?.includes('Saved locally') ?? false`,
      "true",
    );

    await view.click('[data-testid="workbook-name"]');
    await setTextInputByTestId(view, "workbook-name-input", "Q3 Planning");
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="workbook-name"]')?.textContent?.trim() ?? ''`,
      "Q3 Planning",
    );

    await clickButtonByLabel(view, "Conditional formatting");
    await clickButtonByLabel(view, "Collapse inspector");
    await waitForExpression(
      view,
      `String(!!document.querySelector('button[aria-label="Expand inspector"]'))`,
      "true",
    );
    await clickButtonByLabel(view, "Expand inspector");
    await clickButtonByLabel(view, "Close inspector");

    await setCellInputFromStore(view, 0, 0, "Month");
    await setCellInputFromStore(view, 0, 1, "Revenue");
    await setCellInputFromStore(view, 1, 0, "Jan");
    await setCellInputFromStore(view, 1, 1, "10");
    await setSelection(view, 0, 0, 1, 1);
    await clickButtonByLabel(view, "Insert chart");
    await waitForExpression(
      view,
      `document.querySelector('[data-inspector-tab="setup"]')?.getAttribute('aria-selected') ?? ''`,
      "true",
    );
    await view.click('[data-inspector-tab="customize"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-inspector-tab="customize"]')?.getAttribute('aria-selected') ?? ''`,
      "true",
    );
    await waitForExpression(
      view,
      `String((document.querySelector('[data-testid="chart-editor-title-toggle"]')?.getBoundingClientRect().height ?? 0) > 0)`,
      "true",
    );

    await view.click('[data-testid="add-sheet-button"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="toast-viewport"]')?.textContent?.includes('Worksheet added') ?? false`,
      "true",
    );
    for (let index = 0; index < 24; index += 1) {
      await view.click('[data-testid="add-sheet-button"]');
    }
    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('button[aria-label="Scroll sheet tabs left"]');
        return String(button instanceof HTMLButtonElement && !button.disabled);
      })()`,
      "true",
    );
    await clickButtonByLabel(view, "Scroll sheet tabs left");
    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('button[aria-label="Scroll sheet tabs right"]');
        return String(button instanceof HTMLButtonElement && !button.disabled);
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-shell-polish-failure");
    throw new Error(
      `Shell polish WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("reorders sheet tabs by command and pointer drag in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.click('[data-testid="add-sheet-button"]');
    await view.click('[data-testid="add-sheet-button"]');
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1|Sheet2|Sheet3",
    );

    await view.evaluate(`(() => {
      const tabs = Array.from(document.querySelectorAll('[data-testid="sheet-tab"]'));
      const target = tabs[1];
      if (!(target instanceof HTMLButtonElement)) throw new Error('Missing second sheet tab');
      const rect = target.getBoundingClientRect();
      target.dispatchEvent(new MouseEvent('contextmenu', {
        bubbles: true,
        cancelable: true,
        clientX: rect.left + rect.width / 2,
        clientY: rect.top + rect.height / 2,
      }));
    })()`);
    await clickButtonByText(view, "Move sheet left");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet2|Sheet1|Sheet3",
    );

    await view.evaluate(`(() => {
      const tabs = Array.from(document.querySelectorAll('[data-testid="sheet-tab"]'));
      const source = tabs.find((tab) => tab.textContent?.trim() === 'Sheet1');
      const first = tabs[0];
      if (!(source instanceof HTMLButtonElement) || !(first instanceof HTMLButtonElement)) {
        throw new Error('Missing sheet drag source or target');
      }
      const sourceRect = source.getBoundingClientRect();
      const firstRect = first.getBoundingClientRect();
      const pointerId = 91;
      source.dispatchEvent(new PointerEvent('pointerdown', {
        bubbles: true,
        cancelable: true,
        clientX: sourceRect.left + sourceRect.width / 2,
        clientY: sourceRect.top + sourceRect.height / 2,
        button: 0,
        buttons: 1,
        isPrimary: true,
        pointerId,
        pointerType: 'mouse',
      }));
      window.dispatchEvent(new PointerEvent('pointermove', {
        bubbles: true,
        cancelable: true,
        clientX: firstRect.left - 8,
        clientY: firstRect.top + firstRect.height / 2,
        button: 0,
        buttons: 1,
        isPrimary: true,
        pointerId,
        pointerType: 'mouse',
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="sheet-tab-drop-indicator"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const tabs = Array.from(document.querySelectorAll('[data-testid="sheet-tab"]'));
      const first = tabs[0];
      if (!(first instanceof HTMLButtonElement)) throw new Error('Missing first sheet tab');
      const firstRect = first.getBoundingClientRect();
      window.dispatchEvent(new PointerEvent('pointerup', {
        bubbles: true,
        cancelable: true,
        clientX: firstRect.left - 8,
        clientY: firstRect.top + firstRect.height / 2,
        button: 0,
        buttons: 0,
        isPrimary: true,
        pointerId: 91,
        pointerType: 'mouse',
      }));
    })()`);
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1|Sheet2|Sheet3",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="sheet-tab"][aria-selected="true"]')?.textContent?.trim() ?? ''`,
      "Sheet3",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="toast-viewport"]')?.textContent?.includes('Moved Sheet1') ?? false`,
      "true",
    );

    await view.evaluate(`(async () => {
      const { session } = await import('/src/store/spreadsheet-runtime.ts').then(
        (module) => module.getSpreadsheetRuntime(),
      );
      session.undo();
    })()`);
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet2|Sheet1|Sheet3",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-sheet-reorder-failure");
    throw new Error(
      `Sheet reorder WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("duplicates and moves or copies sheets in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 0, "copy me");
    await view.click('[data-testid="add-sheet-button"]');

    const openSheetMenu = async (name: string) => {
      await view.evaluate(`(() => {
        const name = ${JSON.stringify(name)};
        const target = Array.from(
          document.querySelectorAll('[data-testid="sheet-tab"]'),
        ).find((tab) => tab.textContent?.trim() === name);
        if (!(target instanceof HTMLButtonElement)) {
          throw new Error('Missing sheet tab ' + name);
        }
        const rect = target.getBoundingClientRect();
        target.dispatchEvent(new MouseEvent('contextmenu', {
          bubbles: true,
          cancelable: true,
          clientX: rect.left + rect.width / 2,
          clientY: rect.top + rect.height / 2,
        }));
      })()`);
    };

    await openSheetMenu("Sheet1");
    await clickButtonByText(view, "Duplicate sheet");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1|Sheet1 (2)|Sheet2",
    );
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        return engine.getCellData(session.getState().activeSheetId, 0, 0)?.input ?? '';
      })()`,
      "copy me",
    );

    await openSheetMenu("Sheet1");
    await clickButtonByText(view, "Move or copy…");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="move-copy-sheet-dialog"]'))`,
      "true",
    );
    await setSelectValueByTestId(view, "move-copy-sheet-position", "3");
    await clickButtonByText(view, "Move");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1 (2)|Sheet2|Sheet1",
    );

    await openSheetMenu("Sheet1");
    await clickButtonByText(view, "Move or copy…");
    await setSelectValueByTestId(view, "move-copy-sheet-position", "0");
    await clickCheckboxByTestId(view, "move-copy-sheet-copy");
    await clickButtonByText(view, "Copy");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1 (3)|Sheet1 (2)|Sheet2|Sheet1",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="sheet-tab"][aria-selected="true"]')?.textContent?.trim() ?? ''`,
      "Sheet1 (3)",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-sheet-copy-failure");
    throw new Error(
      `Sheet copy WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("hides and recovers worksheets in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.click('[data-testid="add-sheet-button"]');
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1|Sheet2",
    );

    const openSheetMenuWithKeyboard = async (name: string) => {
      await view.evaluate(`(() => {
        const name = ${JSON.stringify(name)};
        const target = Array.from(
          document.querySelectorAll('[data-testid="sheet-tab"]'),
        ).find((tab) => tab.textContent?.trim() === name);
        if (!(target instanceof HTMLButtonElement)) {
          throw new Error('Missing sheet tab ' + name);
        }
        target.focus();
        target.dispatchEvent(new KeyboardEvent('keydown', {
          bubbles: true,
          cancelable: true,
          code: 'F10',
          key: 'F10',
          shiftKey: true,
        }));
      })()`);
      await waitForExpression(
        view,
        `document.activeElement?.textContent?.trim() ?? ''`,
        "Move or copy…",
      );
    };

    await openSheetMenuWithKeyboard("Sheet2");
    await pressKey(view, "End");
    await pressKey(view, "ArrowUp");
    await waitForExpression(
      view,
      `document.activeElement?.textContent?.trim() ?? ''`,
      "Hide sheet",
    );
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="sheet-tab"][aria-selected="true"]')?.textContent?.trim() ?? ''`,
      "Sheet1",
    );
    await waitForExpression(
      view,
      `(async () => {
        const { engine } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const hiddenSheetId = engine.getState().sheetOrder[1];
        return engine.createPersistedState().sheets[hiddenSheetId]?.visibility ?? '';
      })()`,
      "hidden",
    );

    await openSheetMenuWithKeyboard("Sheet1");
    await waitForExpression(
      view,
      `(() => {
        const hide = document.querySelector('[data-testid="hide-sheet-menu-item"]');
        const unhide = document.querySelector('[data-testid="unhide-sheet-menu-item"]');
        return String(hide instanceof HTMLButtonElement && hide.disabled
          && unhide instanceof HTMLButtonElement && !unhide.disabled);
      })()`,
      "true",
    );
    await pressKey(view, "End");
    await waitForExpression(
      view,
      `document.activeElement?.textContent?.trim() ?? ''`,
      "Unhide sheet…",
    );
    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `String(document.activeElement?.getAttribute('data-testid') === 'unhide-sheet-select')`,
      "true",
    );
    await view.evaluate(`document.querySelector('[data-testid="unhide-sheet-submit"]')?.focus()`);
    await pressKey(view, "Tab");
    await waitForExpression(
      view,
      `String(document.activeElement?.getAttribute('data-testid') === 'unhide-sheet-select')`,
      "true",
    );
    await clickButtonByText(view, "Unhide");
    await waitForExpression(
      view,
      `Array.from(document.querySelectorAll('[data-testid="sheet-tab"]')).map((tab) => tab.textContent?.trim()).join('|')`,
      "Sheet1|Sheet2",
    );
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="toast-viewport"]')?.textContent?.includes('Unhidden Sheet2') ?? false`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-sheet-visibility-failure");
    throw new Error(
      `Sheet visibility WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("groups and collapses worksheet rows in a real browser", async () => {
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
      const { session, engine } = await import('/src/store/spreadsheet-runtime.ts').then(
        (module) => module.getSpreadsheetRuntime(),
      );
      session.selection.setRange(
        { row: 1, col: 0 },
        { row: 3, col: engine.getState().config.cols - 1 },
      );
    })()`);
    await rightClickRowHeader(view, 2);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-context-menu-group-rows"]'))`,
      "true",
    );
    await view.click('[data-testid="grid-context-menu-group-rows"]');
    await waitForExpression(
      view,
      `(async () => {
        const { engine } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const sheetId = engine.getState().sheetOrder[0];
        const group = engine.getOutlineGroups(sheetId, 'row')[0];
        const control = group
          ? document.querySelector('[data-testid="outline-control-row-' + group.id + '"]')
          : null;
        return JSON.stringify({
          bounds: group ? [group.start, group.end] : null,
          collapsed: group?.collapsed ?? null,
          control: control?.getAttribute('aria-label') ?? null,
        });
      })()`,
      JSON.stringify({
        bounds: [1, 3],
        collapsed: false,
        control: "Collapse rows 2–4",
      }),
    );
    await view.click('[data-testid^="outline-control-row-"]');
    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const sheetId = engine.getState().sheetOrder[0];
        const group = engine.getOutlineGroups(sheetId, 'row')[0];
        const control = group
          ? document.querySelector('[data-testid="outline-control-row-' + group.id + '"]')
          : null;
        return JSON.stringify({
          collapsed: group?.collapsed ?? null,
          control: control?.getAttribute('aria-label') ?? null,
          hidden: [1, 2, 3].every((row) => engine.isRowHidden(sheetId, row)),
          selection: session.getState().selection.ranges[0],
        });
      })()`,
      JSON.stringify({
        collapsed: true,
        control: "Expand rows 2–4",
        hidden: true,
        selection: {
          start: { row: 4, col: 0 },
          end: { row: 4, col: 25 },
        },
      }),
    );
    await view.evaluate(`(async () => {
      const { session, engine } = await import('/src/store/spreadsheet-runtime.ts').then(
        (module) => module.getSpreadsheetRuntime(),
      );
      const rows = engine.getState().config.rows;
      session.selection.setRange({ row: 0, col: 1 }, { row: rows - 1, col: 4 });
      if (!session.structural.dispatch({ kind: 'groupColumns' })) {
        throw new Error('Expected outer column group');
      }
      session.selection.setRange({ row: 0, col: 2 }, { row: rows - 1, col: 3 });
      if (!session.structural.dispatch({ kind: 'groupColumns' })) {
        throw new Error('Expected nested column group');
      }
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const controls = Array.from(
          document.querySelectorAll('[data-testid^="outline-control-column-"]'),
        );
        const levels = Array.from(
          document.querySelectorAll('[data-testid^="outline-level-column-"]'),
        );
        const tops = controls.map((control) => Math.round(control.getBoundingClientRect().top));
        return JSON.stringify({
          brackets: document.querySelectorAll(
            '[data-testid^="outline-bracket-column-"]',
          ).length,
          labels: controls.map((control) => control.getAttribute('aria-label')),
          levels: levels.map((control) => control.textContent?.trim()),
          selectedLevel: levels.find(
            (control) => control.getAttribute('aria-pressed') === 'true',
          )?.textContent?.trim() ?? null,
          separateTracks: tops.length === 2 && Math.abs(tops[0] - tops[1]) >= 18,
        });
      })()`,
      JSON.stringify({
        brackets: 2,
        labels: ["Collapse columns 2–5", "Collapse columns 3–4"],
        levels: ["1", "2", "3"],
        selectedLevel: "3",
        separateTracks: true,
      }),
    );
    await captureFailure(view, "webview-excel-outline");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-outline-group-failure");
    throw new Error(
      `Worksheet outline WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("keeps collapsed frozen-prefix outline controls accessible in a real browser", async () => {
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
      const { session, engine } = await import('/src/store/spreadsheet-runtime.ts').then(
        (module) => module.getSpreadsheetRuntime(),
      );
      const { rows, cols } = engine.getState().config;
      if (!session.toolbar.setFreezePanes(3, 2)) {
        throw new Error('Expected frozen panes to change');
      }
      session.selection.setRange({ row: 0, col: 0 }, { row: 2, col: cols - 1 });
      if (!session.structural.dispatch({ kind: 'groupRows' })) {
        throw new Error('Expected frozen row group');
      }
      session.selection.setRange({ row: 0, col: 0 }, { row: rows - 1, col: 1 });
      if (!session.structural.dispatch({ kind: 'groupColumns' })) {
        throw new Error('Expected frozen column group');
      }
      const sheetId = engine.getState().sheetOrder[0];
      const rowGroup = engine.getOutlineGroups(sheetId, 'row')[0];
      const columnGroup = engine.getOutlineGroups(sheetId, 'column')[0];
      if (!rowGroup || !columnGroup
        || !session.structural.dispatch({
          kind: 'setOutlineGroupCollapsed',
          axis: 'row',
          groupId: rowGroup.id,
          collapsed: true,
        })
        || !session.structural.dispatch({
          kind: 'setOutlineGroupCollapsed',
          axis: 'column',
          groupId: columnGroup.id,
          collapsed: true,
        })) {
        throw new Error('Expected frozen outline groups to collapse');
      }
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const { engine } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const sheetId = engine.getState().sheetOrder[0];
        const rowGroup = engine.getOutlineGroups(sheetId, 'row')[0];
        const columnGroup = engine.getOutlineGroups(sheetId, 'column')[0];
        const rowControl = rowGroup
          ? document.querySelector('[data-testid="outline-control-row-' + rowGroup.id + '"]')
          : null;
        const columnControl = columnGroup
          ? document.querySelector('[data-testid="outline-control-column-' + columnGroup.id + '"]')
          : null;
        return JSON.stringify({
          columnCollapsed: columnGroup?.collapsed ?? null,
          columnControl: columnControl?.getAttribute('aria-label') ?? null,
          rowCollapsed: rowGroup?.collapsed ?? null,
          rowControl: rowControl?.getAttribute('aria-label') ?? null,
        });
      })()`,
      JSON.stringify({
        columnCollapsed: true,
        columnControl: "Expand columns 1–2",
        rowCollapsed: true,
        rowControl: "Expand rows 1–3",
      }),
    );
    await captureFailure(view, "webview-frozen-prefix-outline");
    await view.click('[data-testid^="outline-control-row-"]');
    await view.click('[data-testid^="outline-control-column-"]');
    await waitForExpression(
      view,
      `(async () => {
        const { engine } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const sheetId = engine.getState().sheetOrder[0];
        return String(
          engine.getOutlineGroups(sheetId, 'row')[0]?.collapsed === false
          && engine.getOutlineGroups(sheetId, 'column')[0]?.collapsed === false
        );
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-frozen-prefix-outline-failure",
    );
    throw new Error(
      `Frozen-prefix outline WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("sets and preserves worksheet tab colors in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);

    const openSheetMenu = async (name: string) => {
      await view.evaluate(`(() => {
        const name = ${JSON.stringify(name)};
        const target = Array.from(
          document.querySelectorAll('[data-testid="sheet-tab"]'),
        ).find((tab) => tab.textContent?.trim() === name);
        if (!(target instanceof HTMLButtonElement)) {
          throw new Error('Missing sheet tab ' + name);
        }
        const rect = target.getBoundingClientRect();
        target.dispatchEvent(new MouseEvent('contextmenu', {
          bubbles: true,
          cancelable: true,
          clientX: rect.left + rect.width / 2,
          clientY: rect.top + rect.height / 2,
        }));
      })()`);
    };

    await openSheetMenu("Sheet1");
    await view.click('[data-testid="sheet-tab-color-menu-item"]');
    await waitForExpression(
      view,
      `String(document.activeElement?.getAttribute('data-testid') === 'sheet-tab-color-none')`,
      "true",
    );
    await pressKey(view, "ArrowRight");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-color') ?? ''`,
      "#ffffff",
    );
    await view.click('[data-testid="sheet-tab-color-submit"]');
    await waitForExpression(
      view,
      `(async () => {
        const { engine } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const sheetId = engine.getState().sheetOrder[0];
        return engine.createPersistedState().sheets[sheetId]?.tabColor ?? '';
      })()`,
      "#ffffff",
    );
    await waitForExpression(
      view,
      `(() => {
        const indicator = document.querySelector('[data-testid="sheet-tab-color-indicator"]');
        return String(indicator instanceof HTMLElement
          && indicator.getAttribute('data-color') === '#ffffff'
          && getComputedStyle(indicator).boxShadow !== 'none');
      })()`,
      "true",
    );

    await view.click('[data-testid="add-sheet-button"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="sheet-tab"]')?.getAttribute('aria-selected') ?? ''`,
      "false",
    );
    await clickButtonByLabel(view, "All sheets");
    await waitForExpression(
      view,
      `(() => {
        const markers = Array.from(document.querySelectorAll(
          '[data-testid="all-sheets-tab-color-marker"]',
        ));
        if (markers.length !== 2) return 'false';
        const white = getComputedStyle(markers[0]);
        const none = getComputedStyle(markers[1]);
        return String(markers[0]?.getAttribute('data-color') === '#ffffff'
          && markers[1]?.getAttribute('data-color') === ''
          && white.borderTopColor !== none.borderTopColor);
      })()`,
      "true",
    );
    await openSheetMenu("Sheet1");
    await view.click('[data-testid="duplicate-sheet-menu-item"]');
    await waitForExpression(
      view,
      `(async () => {
        const { engine } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        return engine.getState().sheetOrder
          .map((sheetId) => engine.getSheetTabColor(sheetId) ?? '')
          .join('|');
      })()`,
      "#ffffff|#ffffff|",
    );
    await waitForExpression(
      view,
      `String(document.querySelectorAll('[data-testid="sheet-tab-color-indicator"]').length)`,
      "2",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-sheet-tab-color-failure");
    throw new Error(
      `Sheet tab color WebView test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("autofills a formula through pointer drag events in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await setCellInputFromStore(view, 0, 1, "7");
    await setCellInputFromStore(view, 0, 0, "=B1");
    await view.evaluate(`(async () => {
      const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then(
        (module) => module.getSpreadsheetRuntime(),
      );
      engine.addCustomFormulaDataValidationRule(session.getState().activeSheetId, {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        formula: '=A1=B1',
        allowBlank: false,
      });
    })()`);
    await setSelection(view, 0, 0, 0, 0);

    await view.evaluate(`(() => {
      const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
      if (!(canvas instanceof HTMLCanvasElement)) {
        throw new Error("Missing grid canvas");
      }

      const rect = canvas.getBoundingClientRect();
      const clientX = Math.round(rect.left + ${ROW_HEADER_WIDTH} + ${DEFAULT_COL_WIDTH} - 1);
      const clientY = Math.round(rect.top + ${COL_HEADER_HEIGHT} + ${DEFAULT_ROW_HEIGHT} - 1);
      const targetY = Math.round(rect.top + ${COL_HEADER_HEIGHT} + ${DEFAULT_ROW_HEIGHT} + 6);
      const pointerInit = {
        bubbles: true,
        cancelable: true,
        clientX,
        clientY,
        button: 0,
        buttons: 1,
        pointerId: 7,
        pointerType: "mouse",
        isPrimary: true,
      };

      canvas.dispatchEvent(new PointerEvent("pointerdown", pointerInit));
      const otherPointerInit = {
        ...pointerInit,
        pointerId: 8,
      };
      document.dispatchEvent(new PointerEvent("pointermove", {
        ...otherPointerInit,
        clientY: targetY,
      }));
      document.dispatchEvent(new PointerEvent("pointerup", {
        ...otherPointerInit,
        buttons: 0,
        clientY: targetY,
      }));
      document.dispatchEvent(new PointerEvent("pointercancel", {
        ...otherPointerInit,
        buttons: 0,
        clientY: targetY,
      }));
      window.__msheetAutofillPointerTest = { pointerInit, targetY };
    })()`);

    await waitForExpression(
      view,
      `(async () => {
        const { getActiveSheet, getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        return getCellData(getActiveSheet().id, 1, 0)?.input ?? '';
      })()`,
      "",
    );

    await view.evaluate(`(() => {
      const drag = window.__msheetAutofillPointerTest;
      if (!drag) {
        throw new Error("Missing active autofill pointer test");
      }

      document.dispatchEvent(new PointerEvent("pointermove", {
        ...drag.pointerInit,
        clientY: drag.targetY,
      }));
      document.dispatchEvent(new PointerEvent("pointerup", {
        ...drag.pointerInit,
        buttons: 0,
        clientY: drag.targetY,
      }));
      delete window.__msheetAutofillPointerTest;
    })()`);

    await waitForExpression(
      view,
      `(async () => {
        const { engine, session } = await import('/src/store/spreadsheet-runtime.ts').then(
          (module) => module.getSpreadsheetRuntime(),
        );
        const sheetId = session.getState().activeSheetId;
        const rule = engine.getDataValidationRule(sheetId, { row: 1, col: 0 });
        return JSON.stringify({
          input: engine.getCellData(sheetId, 1, 0)?.input ?? '',
          condition: rule?.condition ?? null,
        });
      })()`,
      JSON.stringify({
        input: "=B2",
        condition: {
          kind: "customFormula",
          formula: "=A2=B2",
          formulaAnchor: { row: 1, col: 0 },
        },
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-autofill-failure");
    throw new Error(
      `Bun WebView autofill test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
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
