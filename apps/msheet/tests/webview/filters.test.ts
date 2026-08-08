import { test } from "bun:test";
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  captureFailure,
  clearSpreadsheetStorage,
  clickCell,
  ensureWebviewTmpDir,
  origin,
  pressKey,
  scrollGridViewport,
  setSelection,
  waitForActiveCellLabel,
  waitForExpression,
  waitForFormulaBarValue,
  COL_HEADER_HEIGHT,
  ROW_HEADER_WIDTH,
} from "./harness";

test("shows filter header buttons for explicit filter ranges and applies a column value", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await clearSpreadsheetStorage(view);

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
      localStorage.removeItem('msheet-data');

      const data = {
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

      data.sheets[sheetId].cells['0,0'] = { input: 'Status', value: 'Status' };
      data.sheets[sheetId].cells['0,1'] = { input: 'Amount', value: 'Amount' };
      data.sheets[sheetId].cells['1,0'] = { input: 'Open', value: 'Open' };
      data.sheets[sheetId].cells['1,1'] = { input: '10', value: 10 };
      data.sheets[sheetId].cells['2,0'] = { input: 'Closed', value: 'Closed' };
      data.sheets[sheetId].cells['2,1'] = { input: '20', value: 20 };
      data.sheets[sheetId].cells['3,0'] = { input: 'Open', value: 'Open' };
      data.sheets[sheetId].cells['3,1'] = { input: '30', value: 30 };
      data.sheets[sheetId].filters = {
        range: {
          start: { row: 0, col: 0 },
          end: { row: 3, col: 1 },
        },
        criteria: {},
      };
      data.sheets[sheetId].filteredRows = {};
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-button-0"]'))`,
      "true",
    );

    await view.click('[data-testid="filter-header-button-0"]');
    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector('[data-testid="filter-header-menu"]');
        const search = document.querySelector('[data-testid="filter-header-menu-search"]');
        const operator = document.querySelector('[data-testid="filter-header-menu-condition-0-operator"]');
        return String(
          dialog instanceof HTMLElement
          && search instanceof HTMLInputElement
          && operator instanceof HTMLSelectElement
          && dialog.getAttribute('role') === 'dialog'
          && dialog.textContent?.includes('Closed')
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="filter-header-menu-sort-ascending"]');
    await clickCell(view, 1, 0);
    await waitForFormulaBarValue(view, "Closed");

    await view.click('[data-testid="filter-header-button-0"]');
    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector('[data-testid="filter-header-menu"]');
        const search = document.querySelector('[data-testid="filter-header-menu-search"]');
        const operator = document.querySelector('[data-testid="filter-header-menu-condition-0-operator"]');
        return String(
          dialog instanceof HTMLElement
          && search instanceof HTMLInputElement
          && operator instanceof HTMLSelectElement
          && dialog.getAttribute('role') === 'dialog'
          && dialog.textContent?.includes('Closed')
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="filter-header-menu-auto-apply"]');

    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="filter-header-menu-search"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing filter search input');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
      descriptor?.set?.call(input, 'clo');
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector('[data-testid="filter-header-menu"]');
        return String(
          dialog instanceof HTMLElement
          && dialog.textContent?.includes('Closed')
          && !dialog.textContent?.includes('Pending')
        );
      })()`,
      "true",
    );

    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="filter-header-menu-search"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing filter search input');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
      descriptor?.set?.call(input, '');
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector('[data-testid="filter-header-menu"]');
        return String(
          dialog instanceof HTMLElement
          && dialog.textContent?.includes('Closed')
          && dialog.textContent?.includes('Open')
        );
      })()`,
      "true",
    );

    await view.evaluate(`(() => {
      for (const node of document.querySelectorAll('[data-testid^="filter-header-menu-option-"]')) {
        if (!(node instanceof HTMLElement)) continue;
        const text = node.textContent ?? '';
        const checkbox = node.querySelector('input[type="checkbox"]');
        if (!(checkbox instanceof HTMLInputElement)) continue;
        if (text.includes('Open') && checkbox.checked) {
          checkbox.click();
        }
      }
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const options = [...document.querySelectorAll('[data-testid^="filter-header-menu-option-"]')];
        const checked = options.filter((node) => {
          if (!(node instanceof HTMLElement)) return false;
          const checkbox = node.querySelector('input[type="checkbox"]');
          return (
            node.textContent?.includes('Closed')
            && checkbox instanceof HTMLInputElement
            && checkbox.checked
          );
        }).length;
        const totalChecked = options.filter((node) => {
          if (!(node instanceof HTMLElement)) return false;
          const checkbox = node.querySelector('input[type="checkbox"]');
          return checkbox instanceof HTMLInputElement && checkbox.checked;
        }).length;

        return String(checked === 1 && totalChecked === 1);
      })()`,
      "true",
    );

    await view.click('[data-testid="filter-header-menu-apply"]');
    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('[data-testid="filter-header-button-0"]');
        return String(button instanceof HTMLButtonElement && button.dataset.filtered === 'true');
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-filter-header-button-failure");
    throw new Error(
      `Bun WebView filter header button test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("supports keyboard navigation inside the filter header menu in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await clearSpreadsheetStorage(view);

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

      data.sheets[sheetId].cells['0,0'] = { input: 'Status', value: 'Status' };
      data.sheets[sheetId].cells['1,0'] = { input: 'Open', value: 'Open' };
      data.sheets[sheetId].cells['2,0'] = { input: 'Closed', value: 'Closed' };
      data.sheets[sheetId].cells['3,0'] = { input: 'Pending', value: 'Pending' };
      data.sheets[sheetId].filters = {
        range: {
          start: { row: 0, col: 0 },
          end: { row: 3, col: 0 },
        },
        criteria: {},
      };
      data.sheets[sheetId].filteredRows = {};
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-button-0"]'))`,
      "true",
    );

    await view.click('[data-testid="filter-header-button-0"]');
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "filter-header-menu-search",
    );

    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `document.activeElement?.getAttribute('data-testid') ?? ''`,
      "filter-header-menu-select-all-checkbox",
    );

    await pressKey(view, "ArrowDown");
    await waitForExpression(
      view,
      `(() => {
        const active = document.activeElement;
        const row = active instanceof HTMLElement
          ? active.closest('[data-testid^="filter-header-menu-option-"]')
          : null;
        return row?.textContent?.includes('Closed') ? 'Closed' : '';
      })()`,
      "Closed",
    );

    await pressKey(view, "Enter");
    await waitForExpression(
      view,
      `(() => {
        const active = document.activeElement;
        return String(active instanceof HTMLInputElement && active.checked === false);
      })()`,
      "true",
    );

    await pressKey(view, "Escape");
    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector('[data-testid="filter-header-menu"]');
        const active = document.activeElement;
        return String(!dialog && active?.getAttribute('data-testid') === 'filter-header-button-0');
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-filter-keyboard-navigation-failure");
    throw new Error(
      `Bun WebView filter keyboard navigation test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps wheel scrolling inside the filter value checklist", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 800,
    height: 760,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await clearSpreadsheetStorage(view);

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
      const cells = {
        '0,1': { input: 'Status', value: 'Status' },
      };
      for (let row = 1; row <= 80; row += 1) {
        const value = 'Value ' + String(row).padStart(2, '0');
        cells[row + ',1'] = { input: value, value };
      }
      localStorage.setItem('msheet-data', JSON.stringify({
        sheets: {
          sheet_1: {
            id: 'sheet_1',
            name: 'Sheet1',
            cells,
            filters: {
              range: {
                start: { row: 0, col: 1 },
                end: { row: 80, col: 1 },
              },
              criteria: {},
            },
            filteredRows: {},
            borderEdges: {},
            merges: {},
            columnWidths: {},
            rowHeights: {},
          },
        },
        sheetOrder: ['sheet_1'],
        activeSheetId: 'sheet_1',
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-button-1"]'))`,
      "true",
    );
    await view.click('[data-testid="filter-header-button-1"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-menu-option-40"]'))`,
      "true",
    );

    await view.evaluate(`(() => {
      const menu = document.querySelector('[data-testid="filter-header-menu"]');
      const selectAll = document.querySelector('[data-testid="filter-header-menu-select-all-checkbox"]');
      const list = selectAll?.closest('label')?.parentElement;
      const button = document.querySelector('[data-testid="filter-header-button-1"]');
      if (
        !(menu instanceof HTMLElement)
        || !(list instanceof HTMLElement)
        || !(button instanceof HTMLButtonElement)
      ) {
        throw new Error('Missing filter wheel probe elements');
      }

      const listRect = list.getBoundingClientRect();
      const menuRect = menu.getBoundingClientRect();
      menu.style.left = (menuRect.left + ((window.innerWidth / 2) - (listRect.left + (listRect.width / 2)))) + 'px';
      menu.style.top = (menuRect.top + ((window.innerHeight / 2) - (listRect.top + (listRect.height / 2)))) + 'px';
      window.__filterWheelProbe = {
        buttonTop: button.getBoundingClientRect().top,
      };
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const target = document.elementFromPoint(window.innerWidth / 2, window.innerHeight / 2);
        return String(!!target?.closest('[data-testid="filter-header-menu"]'));
      })()`,
      "true",
    );
    await view.click('[data-testid="filter-header-menu-option-0"]');
    await view.scroll(0, 160);

    await waitForExpression(
      view,
      `(() => {
        const probe = window.__filterWheelProbe;
        const selectAll = document.querySelector('[data-testid="filter-header-menu-select-all-checkbox"]');
        const list = selectAll?.closest('label')?.parentElement;
        const button = document.querySelector('[data-testid="filter-header-button-1"]');
        return JSON.stringify({
          checklistScrolled: list instanceof HTMLElement && list.scrollTop > 0,
          sheetStayedStill: (
            probe
            && button instanceof HTMLButtonElement
            && Math.abs(button.getBoundingClientRect().top - probe.buttonTop) <= 1
          ),
        });
      })()`,
      JSON.stringify({
        checklistScrolled: true,
        sheetStayedStill: true,
      }),
    );

    await view.evaluate(`(() => {
      const selectAll = document.querySelector('[data-testid="filter-header-menu-select-all-checkbox"]');
      const list = selectAll?.closest('label')?.parentElement;
      const button = document.querySelector('[data-testid="filter-header-button-1"]');
      if (!(list instanceof HTMLElement) || !(button instanceof HTMLButtonElement)) {
        throw new Error('Missing filter wheel boundary probe elements');
      }
      list.scrollTop = list.scrollHeight;
      window.__filterWheelProbe.buttonTop = button.getBoundingClientRect().top;
    })()`);
    await view.scroll(0, 160);

    await waitForExpression(
      view,
      `(() => {
        const probe = window.__filterWheelProbe;
        const button = document.querySelector('[data-testid="filter-header-button-1"]');
        return String(
          probe
          && button instanceof HTMLButtonElement
          && Math.abs(button.getBoundingClientRect().top - probe.buttonTop) <= 1
        );
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-filter-checklist-wheel-failure");
    throw new Error(
      `Bun WebView filter checklist wheel test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps filter header buttons aligned while virtual scrolling", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1287,
    height: 945,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await clearSpreadsheetStorage(view);

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
      localStorage.setItem('msheet-data', JSON.stringify({
        sheets: {
          sheet_1: {
            id: 'sheet_1',
            name: 'Sheet1',
            cells: {
              '20,5': { input: 'Product', value: 'Product' },
              '20,6': { input: 'Qty', value: 'Qty' },
              '20,7': { input: 'Date', value: 'Date' },
              '21,5': { input: 'P1', value: 'P1' },
              '21,6': { input: '9', value: 9 },
              '21,7': { input: '01/03/2026', value: '01/03/2026' },
              '22,5': { input: 'P2', value: 'P2' },
              '22,6': { input: '66', value: 66 },
              '22,7': { input: '05/02/2026', value: '05/02/2026' },
            },
            filters: {
              range: {
                start: { row: 20, col: 5 },
                end: { row: 22, col: 7 },
              },
              criteria: {},
            },
            filteredRows: {},
            borderEdges: {},
            merges: {},
            columnWidths: {},
            rowHeights: {},
          },
        },
        sheetOrder: ['sheet_1'],
        activeSheetId: 'sheet_1',
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-button-5"]'))`,
      "true",
    );

    const scrollLeft = 4 * DEFAULT_COL_WIDTH;
    const scrollTop = 18 * DEFAULT_ROW_HEIGHT;
    await scrollGridViewport(view, { scrollLeft, scrollTop });

    await waitForExpression(
      view,
      `(() => {
        const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        const button = document.querySelector('[data-testid="filter-header-button-5"]');
        if (!(canvas instanceof HTMLCanvasElement) || !(button instanceof HTMLButtonElement)) {
          return 'missing';
        }

        const canvasRect = canvas.getBoundingClientRect();
        const buttonRect = button.getBoundingClientRect();
        const expectedLeft = canvasRect.left + ${ROW_HEADER_WIDTH}
          + (${5 * DEFAULT_COL_WIDTH} - ${scrollLeft})
          + ${DEFAULT_COL_WIDTH}
          - buttonRect.width
          - 4;
        const expectedTop = canvasRect.top + ${COL_HEADER_HEIGHT}
          + (${20 * DEFAULT_ROW_HEIGHT} - ${scrollTop})
          + Math.max(2, Math.round((${DEFAULT_ROW_HEIGHT} - buttonRect.height) / 2));

        return JSON.stringify({
          leftAligned: Math.abs(buttonRect.left - expectedLeft) <= 1,
          topAligned: Math.abs(buttonRect.top - expectedTop) <= 1,
          visible: buttonRect.left >= canvasRect.left
            && buttonRect.top >= canvasRect.top
            && buttonRect.right <= canvasRect.right
            && buttonRect.bottom <= canvasRect.bottom,
        });
      })()`,
      JSON.stringify({
        leftAligned: true,
        topAligned: true,
        visible: true,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-filter-button-scroll-alignment-failure");
    throw new Error(
      `Bun WebView filter button scroll alignment test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("creates and clears a filter from the toolbar toggle using the current region in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await clearSpreadsheetStorage(view);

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

      data.sheets[sheetId].cells['0,0'] = { input: 'Status', value: 'Status' };
      data.sheets[sheetId].cells['0,1'] = { input: 'Amount', value: 'Amount' };
      data.sheets[sheetId].cells['1,0'] = { input: 'Open', value: 'Open' };
      data.sheets[sheetId].cells['1,1'] = { input: '10', value: 10 };
      data.sheets[sheetId].cells['2,0'] = { input: 'Closed', value: 'Closed' };
      data.sheets[sheetId].cells['2,1'] = { input: '20', value: 20 };
      data.sheets[sheetId].cells['3,0'] = { input: 'Pending', value: 'Pending' };
      data.sheets[sheetId].cells['3,1'] = { input: '30', value: 30 };
      delete data.sheets[sheetId].filters;
      data.sheets[sheetId].filteredRows = {};
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="toolbar-filter-toggle"]'))`,
      "true",
    );

    await setSelection(view, 2, 1, 2, 1);
    await waitForActiveCellLabel(view, "B3");
    await waitForExpression(view, `document.querySelector('[data-testid="toolbar-filter-toggle"]')?.getAttribute('aria-label') ?? ''`, "Create filter");
    await view.click('[data-testid="toolbar-filter-toggle"]');

    await waitForExpression(
      view,
      `String(
        !!document.querySelector('[data-testid="filter-header-button-0"]')
        && !!document.querySelector('[data-testid="filter-header-button-1"]')
      )`,
      "true",
    );
    await waitForExpression(view, `document.querySelector('[data-testid="toolbar-filter-toggle"]')?.getAttribute('aria-label') ?? ''`, "Clear filter");
    await waitForExpression(
      view,
      `(() => {
        const raw = localStorage.getItem('msheet-data');
        if (!raw) return '';
        const data = JSON.parse(raw);
        const sheetId = data.sheetOrder?.[0];
        const range = data.sheets?.[sheetId]?.filters?.range;
        return range ? JSON.stringify(range) : '';
      })()`,
      '{"start":{"row":0,"col":0},"end":{"row":3,"col":1}}',
    );

    await view.click('[data-testid="toolbar-filter-toggle"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="toolbar-filter-toggle"]')?.getAttribute('aria-label') ?? ''`,
      "Create filter",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-toolbar-filter-toggle-failure");
    throw new Error(
      `Bun WebView toolbar filter toggle test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("shows color filter options and sorts or filters by fill color in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await clearSpreadsheetStorage(view);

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

      data.sheets[sheetId].cells['0,0'] = { input: 'Status', value: 'Status' };
      data.sheets[sheetId].cells['1,0'] = { input: 'Pending', value: 'Pending' };
      data.sheets[sheetId].cells['2,0'] = { input: 'Open', value: 'Open', format: { bgColor: '#34A853' } };
      data.sheets[sheetId].cells['3,0'] = { input: 'Closed', value: 'Closed' };
      data.sheets[sheetId].filters = {
        range: {
          start: { row: 0, col: 0 },
          end: { row: 3, col: 0 },
        },
        criteria: {},
      };
      data.sheets[sheetId].filteredRows = {};
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-button-0"]'))`,
      "true",
    );

    await view.click('[data-testid="filter-header-button-0"]');
    await waitForExpression(
      view,
      `(() => {
        const dialog = document.querySelector('[data-testid="filter-header-menu"]');
        const sortColor = document.querySelector('[data-testid="filter-header-menu-sort-color"]');
        const filterColor = document.querySelector('[data-testid="filter-header-menu-filter-color"]');
        return String(
          dialog instanceof HTMLElement
          && sortColor instanceof HTMLButtonElement
          && filterColor instanceof HTMLButtonElement
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="filter-header-menu-filter-color"]');
    await waitForExpression(
      view,
      `(() => {
        const trigger = document.querySelector('[data-testid="filter-header-menu-filter-color"]');
        const menu = document.querySelector('[data-testid="filter-header-menu-filter-color-menu"]');
        const bgTarget = document.querySelector('[data-testid="filter-header-menu-filter-color-target-bgColor"]');
        const textTarget = document.querySelector('[data-testid="filter-header-menu-filter-color-target-textColor"]');
        if (!(trigger instanceof HTMLButtonElement) || !(menu instanceof HTMLElement)) {
          return "false";
        }
        const triggerRect = trigger.getBoundingClientRect();
        const menuRect = menu.getBoundingClientRect();
        return String(
          bgTarget instanceof HTMLButtonElement
          && textTarget instanceof HTMLButtonElement
          && textTarget.disabled
          && Math.abs(menuRect.left - triggerRect.left) <= 12
          && menuRect.top >= triggerRect.bottom - 2
        );
      })()`,
      "true",
    );
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="filter-header-menu-search"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing filter search input');
      }
      input.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }));
      input.dispatchEvent(new MouseEvent('mousedown', { bubbles: true }));
      input.focus();
      input.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
      input.dispatchEvent(new MouseEvent('click', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `String(!document.querySelector('[data-testid="filter-header-menu-filter-color-menu"]'))`,
      "true",
    );
    await view.click('[data-testid="filter-header-menu-filter-color"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-menu-filter-color-target-bgColor"]'))`,
      "true",
    );
    await view.click('[data-testid="filter-header-menu-filter-color-target-bgColor"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-menu-filter-color-option-bgColor-34a853"]'))`,
      "true",
    );
    await view.click('[data-testid="filter-header-menu-filter-color-option-bgColor-34a853"]');

    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('[data-testid="filter-header-button-0"]');
        const trigger = document.querySelector('[data-testid="filter-header-menu-filter-color"]');
        return String(
          button instanceof HTMLButtonElement
          && button.dataset.filtered === 'true'
          && trigger instanceof HTMLButtonElement
          && trigger.textContent?.includes('Cell Color')
        );
      })()`,
      "true",
    );

    await view.click('[data-testid="filter-header-menu-clear-filter"]');

    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('[data-testid="filter-header-button-0"]');
        return String(button instanceof HTMLButtonElement && button.dataset.filtered !== 'true');
      })()`,
      "true",
    );

    await view.click('[data-testid="filter-header-menu-sort-color"]');
    await waitForExpression(
      view,
      `(() => {
        const bgTarget = document.querySelector('[data-testid="filter-header-menu-sort-color-target-bgColor"]');
        const textTarget = document.querySelector('[data-testid="filter-header-menu-sort-color-target-textColor"]');
        return String(
          bgTarget instanceof HTMLButtonElement
          && textTarget instanceof HTMLButtonElement
          && textTarget.disabled
        );
      })()`,
      "true",
    );
    await view.click('[data-testid="filter-header-menu-sort-color-target-bgColor"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-menu-sort-color-option-bgColor-34a853"]'))`,
      "true",
    );
    await view.click('[data-testid="filter-header-menu-sort-color-option-bgColor-34a853"]');

    await clickCell(view, 1, 0);
    await waitForFormulaBarValue(view, "Open");

    await view.click('[data-testid="filter-header-button-0"]');
    await waitForExpression(
      view,
      `(() => {
        const trigger = document.querySelector('[data-testid="filter-header-menu-sort-color"]');
        return String(trigger instanceof HTMLButtonElement && trigger.textContent?.includes('Cell Color'));
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-filter-color-failure");
    throw new Error(
      `Bun WebView filter color test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("adapts filter condition operators to a numeric column in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await clearSpreadsheetStorage(view);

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
      data.thousandsSeparator = '.';
      data.sheets[sheetId].cells['0,0'] = { input: 'Product', value: 'Product' };
      data.sheets[sheetId].cells['0,1'] = { input: 'Amount', value: 'Amount' };
      data.sheets[sheetId].cells['1,0'] = { input: 'P1', value: 'P1' };
      data.sheets[sheetId].cells['1,1'] = { input: '1,5', value: 1.5 };
      data.sheets[sheetId].cells['2,0'] = { input: 'P2', value: 3 };
      data.sheets[sheetId].cells['2,1'] = { input: '3', value: 3 };
      data.sheets[sheetId].cells['3,0'] = { input: 'P3', value: 'P3' };
      data.sheets[sheetId].cells['3,1'] = { input: '12,5', value: 12.5 };
      data.sheets[sheetId].filters = {
        range: {
          start: { row: 0, col: 0 },
          end: { row: 3, col: 1 },
        },
        criteria: {},
      };
      data.sheets[sheetId].filteredRows = {};
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-button-1"]'))`,
      "true",
    );

    await view.click('[data-testid="filter-header-button-1"]');
    await waitForExpression(
      view,
      `(() => {
        const operator = document.querySelector('[data-testid="filter-header-menu-condition-0-operator"]');
        if (!(operator instanceof HTMLSelectElement)) {
          return 'false';
        }
        const values = [...operator.options].map((option) => option.value);
        return String(
          values.includes('greaterThan')
          && values.includes('blank')
          && !values.includes('beginsWith')
        );
      })()`,
      "true",
    );

    await view.evaluate(`(() => {
      const operator = document.querySelector('[data-testid="filter-header-menu-condition-0-operator"]');
      if (!(operator instanceof HTMLSelectElement)) {
        throw new Error('Missing numeric operator select');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value');
      descriptor?.set?.call(operator, 'greaterThan');
      operator.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="filter-header-menu-condition-0-value"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing numeric condition input');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
      descriptor?.set?.call(input, '2,5');
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('[data-testid="filter-header-button-1"]');
        return String(button instanceof HTMLButtonElement && button.dataset.filtered === 'true');
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-filter-numeric-column-failure");
    throw new Error(
      `Bun WebView numeric filter menu test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("adapts filter condition operators to a date column in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await clearSpreadsheetStorage(view);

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

      const dateSerial = (year, month, day) =>
        (Date.UTC(year, month - 1, day) - Date.UTC(1899, 11, 30)) / 86400000;

      data.locale = 'en-US';
      data.dateOrderPreference = 'mdy';
      data.sheets[sheetId].cells['0,0'] = { input: 'Due', value: 'Due' };
      data.sheets[sheetId].cells['1,0'] = {
        input: '1/1/2024',
        value: dateSerial(2024, 1, 1),
        source: { kind: 'temporal', temporalKind: 'date' },
      };
      data.sheets[sheetId].cells['2,0'] = {
        input: '1/2/2024',
        value: dateSerial(2024, 1, 2),
        source: { kind: 'temporal', temporalKind: 'date' },
      };
      data.sheets[sheetId].cells['3,0'] = {
        input: '1/3/2024',
        value: dateSerial(2024, 1, 3),
        source: { kind: 'temporal', temporalKind: 'date' },
      };
      data.sheets[sheetId].filters = {
        range: {
          start: { row: 0, col: 0 },
          end: { row: 3, col: 0 },
        },
        criteria: {},
      };
      data.sheets[sheetId].filteredRows = {};
      localStorage.setItem('msheet-data', JSON.stringify(data));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="filter-header-button-0"]'))`,
      "true",
    );

    await view.click('[data-testid="filter-header-button-0"]');
    await waitForExpression(
      view,
      `(() => {
        const operator = document.querySelector('[data-testid="filter-header-menu-condition-0-operator"]');
        if (!(operator instanceof HTMLSelectElement)) {
          return 'false';
        }
        const values = [...operator.options].map((option) => option.value);
        const labels = [...operator.options].map((option) => option.textContent?.trim() ?? '');
        return String(
          values.includes('dateAfter')
          && values.includes('dateBefore')
          && values.includes('dateEquals')
          && labels.includes('After')
          && labels.includes('On Date')
          && !values.includes('greaterThan')
          && !values.includes('beginsWith')
        );
      })()`,
      "true",
    );

    await view.evaluate(`(() => {
      const operator = document.querySelector('[data-testid="filter-header-menu-condition-0-operator"]');
      if (!(operator instanceof HTMLSelectElement)) {
        throw new Error('Missing date operator select');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, 'value');
      descriptor?.set?.call(operator, 'dateAfter');
      operator.dispatchEvent(new Event('change', { bubbles: true }));
    })()`);
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="filter-header-menu-condition-0-value"]');
      if (!(input instanceof HTMLInputElement)) {
        throw new Error('Missing date condition input');
      }
      const descriptor = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
      descriptor?.set?.call(input, '1/2/2024');
      input.dispatchEvent(new Event('input', { bubbles: true }));
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const button = document.querySelector('[data-testid="filter-header-button-0"]');
        return String(button instanceof HTMLButtonElement && button.dataset.filtered === 'true');
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-filter-date-column-failure");
    throw new Error(
      `Bun WebView date filter menu test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
