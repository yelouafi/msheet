import { test } from "bun:test";
import {
  captureFailure,
  clickColumnHeader,
  clickRowHeader,
  ensureWebviewTmpDir,
  openSubmenuTrigger,
  origin,
  rightClickActiveSelection,
  rightClickCell,
  rightClickColumnHeader,
  rightClickRowHeader,
  selectCellFromNameBox,
  waitForClipboardMode,
  waitForExpression,
} from "./harness";

test("shows a grid context menu with clipboard and structural actions", async () => {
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

      data.sheets[sheetId].cells['0,0'] = {
        input: '=1+1',
        value: null,
      };
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );

    await selectCellFromNameBox(view, "A1");
    await view.click('button[aria-label="Copy"]');
    await waitForClipboardMode(view, "copy");

    await selectCellFromNameBox(view, "B1");
    await rightClickActiveSelection(view);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-context-menu"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="grid-context-menu"]');
        const pasteSpecial = document.querySelector('[data-testid="grid-context-menu-paste-special-trigger"]');
        if (!(menu instanceof HTMLElement) || !(pasteSpecial instanceof HTMLButtonElement)) {
          return 'false';
        }
        return String(
          menu.textContent?.includes('Cut')
          && menu.textContent?.includes('Copy')
          && menu.textContent?.includes('Paste')
          && menu.textContent?.includes('Paste special')
          && menu.textContent?.includes('Clear content')
          && menu.textContent?.includes('Insert rows above')
          && menu.textContent?.includes('Insert columns left')
          && !pasteSpecial.disabled
        );
      })()`,
      "true",
    );
    await openSubmenuTrigger(view, '[data-testid="grid-context-menu-paste-special-trigger"]');
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="grid-context-menu"]');
        const trigger = document.querySelector('[data-testid="grid-context-menu-paste-special-trigger"]');
        const submenu = document.querySelector('[data-testid="grid-context-menu-paste-special"]');
        if (
          !(menu instanceof HTMLElement)
          || !(trigger instanceof HTMLElement)
          || !(submenu instanceof HTMLElement)
        ) {
          return 'false';
        }

        const menuRect = menu.getBoundingClientRect();
        const triggerRect = trigger.getBoundingClientRect();
        const submenuRect = submenu.getBoundingClientRect();
        const text = submenu.textContent ?? '';
        const isHorizontallyAttached =
          submenuRect.left >= menuRect.right - 24
          && submenuRect.left <= menuRect.right + 12;
        const isVerticallyAligned = Math.abs(submenuRect.top - (triggerRect.top - 4)) <= 16;
        return String(
          text.includes('Values')
          && text.includes('Formats')
          && isHorizontallyAttached
          && isVerticallyAligned
        );
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-grid-context-menu-failure");
    throw new Error(
      `Bun WebView grid context menu test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows row and column scoped menus when right-clicking inside selected axes", async () => {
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
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );

    await selectCellFromNameBox(view, "A1");
    await view.click('button[aria-label="Copy"]');
    await waitForClipboardMode(view, "copy");

    await clickColumnHeader(view, 1);
    await rightClickCell(view, 5, 1);
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="grid-context-menu"]');
        if (!(menu instanceof HTMLElement)) {
          return 'false';
        }

        return String(
          menu.getAttribute('aria-label') === 'Column actions'
          && menu.textContent?.includes('Cut')
          && menu.textContent?.includes('Copy')
          && menu.textContent?.includes('Paste')
          && menu.textContent?.includes('Paste special')
          && menu.textContent?.includes('Hide columns')
          && menu.textContent?.includes('Clear content')
          && menu.textContent?.includes('Insert columns left')
          && !menu.textContent?.includes('Insert rows above')
        );
      })()`,
      "true",
    );

    await clickRowHeader(view, 4);
    await rightClickCell(view, 4, 3);
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="grid-context-menu"]');
        if (!(menu instanceof HTMLElement)) {
          return 'false';
        }

        return String(
          menu.getAttribute('aria-label') === 'Row actions'
          && menu.textContent?.includes('Cut')
          && menu.textContent?.includes('Copy')
          && menu.textContent?.includes('Paste')
          && menu.textContent?.includes('Paste special')
          && menu.textContent?.includes('Hide rows')
          && menu.textContent?.includes('Clear content')
          && menu.textContent?.includes('Insert rows above')
          && !menu.textContent?.includes('Insert columns left')
        );
      })()`,
      "true",
    );

    await openSubmenuTrigger(view, '[data-testid="grid-context-menu-paste-special-trigger"]');
    await waitForExpression(
      view,
      `(() => {
        const submenu = document.querySelector('[data-testid="grid-context-menu-paste-special"]');
        if (!(submenu instanceof HTMLElement)) {
          return 'false';
        }

        return String(
          submenu.textContent?.includes('Values')
          && submenu.textContent?.includes('Formats')
          && submenu.textContent?.includes('Formulas')
          && !submenu.textContent?.includes('Column widths')
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="grid-context-menu-hide-rows"]');
    await rightClickRowHeader(view, 5);
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="grid-context-menu"]');
        if (!(menu instanceof HTMLElement)) {
          return 'false';
        }

        return String(
          menu.getAttribute('aria-label') === 'Row actions'
          && menu.textContent?.includes('Show hidden rows')
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="grid-context-menu-show-hidden-rows"]');
    await rightClickColumnHeader(view, 1);
    await view.click('[data-testid="grid-context-menu-hide-columns"]');
    await waitForExpression(
      view,
      `(async () => {
        const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/store/cell-model.ts');
      const { setActiveCell, setSelection } = await import('/src/store/selection-model.ts');
      const { setTableColumnTotal } = await import('/src/store/table-structure-model.ts');
        const sheet = getActiveSheet();
        return String(sheet.hiddenColumns?.[1] === true);
      })()`,
      "true",
    );
    await rightClickColumnHeader(view, 2);
    await waitForExpression(
      view,
      `(() => {
        const menu = document.querySelector('[data-testid="grid-context-menu"]');
        if (!(menu instanceof HTMLElement)) {
          return 'false';
        }

        return String(
          menu.getAttribute('aria-label') === 'Column actions'
          && menu.textContent?.includes('Show hidden columns')
        );
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-grid-axis-context-menu-failure");
    throw new Error(
      `Bun WebView grid axis context menu test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
