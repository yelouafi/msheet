import { test } from "bun:test";
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  captureFailure,
  clickCellThroughHitTarget,
  ensureWebviewTmpDir,
  origin,
  waitForActiveCellLabel,
  waitForExpression,
  waitForGridLayoutReady,
} from "./harness";

async function clickCellThroughGridPointerHandler(
  view: Bun.WebView,
  row: number,
  col: number,
  pointerId: number,
): Promise<void> {
  await view.evaluate(`(() => {
    const surface = document.querySelector('[data-testid="grid-surface"]');
    const columnHeader = document.querySelector('[data-testid="column-header-cell-${col}"]');
    const rowHeader = document.querySelector('[data-testid="row-header-cell-${row}"]');
    if (
      !(surface instanceof HTMLElement)
      || !(columnHeader instanceof HTMLElement)
      || !(rowHeader instanceof HTMLElement)
    ) {
      throw new Error('Missing grid surface or hit target');
    }

    const reactPropsKey = Object.keys(surface).find((key) => key.startsWith('__reactProps'));
    const onPointerDown = reactPropsKey ? surface[reactPropsKey]?.onPointerDown : null;
    if (typeof onPointerDown !== 'function') {
      throw new Error('Missing grid pointer handler');
    }

    const columnRect = columnHeader.getBoundingClientRect();
    const rowRect = rowHeader.getBoundingClientRect();
    const clientX = Math.round(columnRect.left + (columnRect.width / 2));
    const clientY = Math.round(rowRect.top + (rowRect.height / 2));
    const init = {
      bubbles: true,
      cancelable: true,
      clientX,
      clientY,
      button: 0,
      buttons: 1,
      pointerId: ${pointerId},
      pointerType: 'mouse',
      isPrimary: true,
    };

    onPointerDown({
      ...init,
      currentTarget: {
        setPointerCapture() {},
        hasPointerCapture() { return false; },
        releasePointerCapture() {},
      },
      preventDefault() {},
      stopPropagation() {},
      shiftKey: false,
      metaKey: false,
      ctrlKey: false,
      detail: 1,
    });
    document.dispatchEvent(new PointerEvent('pointerup', { ...init, buttons: 0 }));
  })()`);
}

test("selects horizontally scrolled cells while the conditional format panel is open", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1287,
    height: 945,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );

    await view.click('button[aria-label="Conditional formatting"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="complementary"][aria-label="Conditional formatting"]'))`,
      "true",
    );
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.scrollLeft = ${8 * DEFAULT_COL_WIDTH};
      grid.dispatchEvent(new Event('scroll', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        return grid instanceof HTMLElement ? String(grid.scrollLeft) : '';
      })()`,
      String(8 * DEFAULT_COL_WIDTH),
    );

    await clickCellThroughHitTarget(view, 0, 13);
    await waitForActiveCellLabel(view, "N1");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-conditional-format-panel-hit-test-failure");
    throw new Error(
      `Bun WebView conditional format panel hit-test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps horizontally scrolled body borders behind sticky row headers", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1287,
    height: 945,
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
            cells: {},
            borderEdges: {
              'v:3:4': {
                start: {
                  style: { color: '#111827', width: 4, lineStyle: 'solid' },
                  order: 1,
                },
              },
            },
            merges: {},
            columnWidths: {},
            rowHeights: {},
            hiddenColumns: {},
            hiddenRows: {},
          },
        },
        sheetOrder: ['sheet_1'],
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-border-edge-key="v:3:4"]'))`,
      "true",
    );
    await waitForGridLayoutReady(view);

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.scrollLeft = ${Math.round((3 * DEFAULT_COL_WIDTH) + 25)};
      grid.dispatchEvent(new Event('scroll', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        return grid instanceof HTMLElement ? String(grid.scrollLeft) : '';
      })()`,
      String(Math.round((3 * DEFAULT_COL_WIDTH) + 25)),
    );

    await waitForExpression(
      view,
      `(() => {
        const rowHeader = document.querySelector('[data-testid="row-header-cell-4"]');
        const borderOverlay = document.querySelector('[data-testid="border-overlay"]');
        const edge = document.querySelector('[data-border-edge-key="v:3:4"]');
        if (
          !(rowHeader instanceof HTMLElement)
          || !(borderOverlay instanceof HTMLElement)
        ) {
          return 'missing';
        }
        if (!(edge instanceof HTMLElement)) return 'true';

        borderOverlay.style.pointerEvents = 'auto';
        edge.style.pointerEvents = 'auto';

        const rowHeaderRect = rowHeader.getBoundingClientRect();
        const edgeRect = edge.getBoundingClientRect();
        const clientX = Math.round(edgeRect.left + (edgeRect.width / 2));
        const clientY = Math.round(edgeRect.top + (edgeRect.height / 2));
        const hit = document.elementFromPoint(clientX, clientY);
        const hitTestId = hit instanceof Element
          ? hit.closest('[data-testid]')?.getAttribute('data-testid') ?? ''
          : '';

        return String(
            clientX >= rowHeaderRect.left
            && clientX <= rowHeaderRect.right
            && clientY >= rowHeaderRect.top
            && clientY <= rowHeaderRect.bottom
            && hitTestId === 'row-header-cell-4'
        );
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-row-header-border-layering-failure");
    throw new Error(
      `Bun WebView row header border layering test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps scrolled body borders behind the sticky corner header", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1287,
    height: 945,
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
            cells: {},
            borderEdges: {
              'v:3:4': {
                start: {
                  style: { color: '#111827', width: 4, lineStyle: 'solid' },
                  order: 1,
                },
              },
            },
            merges: {},
            columnWidths: {},
            rowHeights: {},
            hiddenColumns: {},
            hiddenRows: {},
          },
        },
        sheetOrder: ['sheet_1'],
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-border-edge-key="v:3:4"]'))`,
      "true",
    );
    await waitForGridLayoutReady(view);

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.scrollLeft = ${Math.round((3 * DEFAULT_COL_WIDTH) + 25)};
      grid.scrollTop = ${Math.round((4 * DEFAULT_ROW_HEIGHT) + 12)};
      grid.dispatchEvent(new Event('scroll', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        return grid instanceof HTMLElement
          ? JSON.stringify({ left: grid.scrollLeft, top: grid.scrollTop })
          : '';
      })()`,
      JSON.stringify({
        left: Math.round((3 * DEFAULT_COL_WIDTH) + 25),
        top: Math.round((4 * DEFAULT_ROW_HEIGHT) + 12),
      }),
    );

    await waitForExpression(
      view,
      `(() => {
        const corner = document.querySelector('[data-testid="corner-header-hitbox"]');
        const borderOverlay = document.querySelector('[data-testid="border-overlay"]');
        const edge = document.querySelector('[data-border-edge-key="v:3:4"]');
        if (
          !(corner instanceof HTMLElement)
          || !(borderOverlay instanceof HTMLElement)
        ) {
          return 'missing';
        }
        if (!(edge instanceof HTMLElement)) return 'true';

        borderOverlay.style.pointerEvents = 'auto';
        edge.style.pointerEvents = 'auto';

        const cornerRect = corner.getBoundingClientRect();
        const edgeRect = edge.getBoundingClientRect();
        const clientX = Math.round(edgeRect.left + (edgeRect.width / 2));
        const clientY = Math.round(edgeRect.top + (edgeRect.height / 2));
        const hit = document.elementFromPoint(clientX, clientY);
        const hitTestId = hit instanceof Element
          ? hit.closest('[data-testid]')?.getAttribute('data-testid') ?? ''
          : '';

        return String(
            clientX >= cornerRect.left
            && clientX <= cornerRect.right
            && clientY >= cornerRect.top
            && clientY <= cornerRect.bottom
            && hitTestId !== 'border-overlay'
        );
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-corner-header-border-layering-failure");
    throw new Error(
      `Bun WebView corner header border layering test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("clips the first-column selection edge while scrolling back into view", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1287,
    height: 945,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      localStorage.removeItem('msheet-data');
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );
    await waitForGridLayoutReady(view);
    await clickCellThroughHitTarget(view, 0, 0);
    await waitForActiveCellLabel(view, "A1");
    await waitForExpression(
      view,
      `(() => {
        const outline = document.querySelector('[data-testid="selection-outline"]');
        return String(outline instanceof HTMLElement && !!outline.querySelector('[data-selection-side="left"]'));
      })()`,
      "true",
    );

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.scrollLeft = ${2 * DEFAULT_COL_WIDTH};
      grid.dispatchEvent(new Event('scroll', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        return grid instanceof HTMLElement ? String(grid.scrollLeft) : '';
      })()`,
      String(2 * DEFAULT_COL_WIDTH),
    );

    const partialScrollLeft = Math.round(DEFAULT_COL_WIDTH / 2);
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.scrollLeft = ${partialScrollLeft};
      grid.dispatchEvent(new Event('scroll', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        return grid instanceof HTMLElement ? String(grid.scrollLeft) : '';
      })()`,
      String(partialScrollLeft),
    );
    await waitForExpression(
      view,
      `(() => {
        const outline = document.querySelector('[data-testid="selection-outline"]');
        if (!(outline instanceof HTMLElement)) return 'missing';

        return String(!outline.querySelector('[data-selection-side="left"]'));
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-first-column-selection-clip-failure");
    throw new Error(
      `Bun WebView first-column selection clipping test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps the column header bottom stroke unclipped after horizontal scroll", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1287,
    height: 945,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");

    await view.evaluate(`(() => {
      localStorage.removeItem('msheet-data');
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );
    await waitForGridLayoutReady(view);

    const scrollLeft = 6 * DEFAULT_COL_WIDTH;
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.scrollLeft = ${scrollLeft};
      grid.dispatchEvent(new Event('scroll', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        return grid instanceof HTMLElement ? String(grid.scrollLeft) : '';
      })()`,
      String(scrollLeft),
    );

    await waitForExpression(
      view,
      `(() => {
        const row = document.querySelector('[data-testid="column-header-row"]');
        if (!(row instanceof HTMLElement)) return 'missing';

        const clipPath = getComputedStyle(row).clipPath;
        return String(clipPath !== 'none' && clipPath.includes('-1px'));
      })()`,
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-column-header-bottom-stroke-failure");
    throw new Error(
      `Bun WebView column header bottom stroke test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("clips scrolled body borders at frozen pane boundaries", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1287,
    height: 945,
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
            cells: {},
            borderEdges: {
              'h:7:4': {
                start: {
                  style: { color: '#111827', width: 4, lineStyle: 'solid' },
                  order: 1,
                },
              },
              'v:5:5': {
                start: {
                  style: { color: '#111827', width: 4, lineStyle: 'solid' },
                  order: 2,
                },
              },
            },
            frozenRows: 3,
            frozenColumns: 2,
            merges: {},
            columnWidths: {},
            rowHeights: {},
            hiddenColumns: {},
            hiddenRows: {},
          },
        },
        sheetOrder: ['sheet_1'],
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(
        !!document.querySelector('[data-testid="freeze-pane-vertical-divider"]')
        && !!document.querySelector('[data-testid="freeze-pane-horizontal-divider"]')
      )`,
      "true",
    );
    await view.evaluate(`(async () => {
      const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
      useSpreadsheetStore.getState().setActiveCell({ row: 0, col: 0 });
    })()`);
    await waitForActiveCellLabel(view, "A1");
    await waitForGridLayoutReady(view);

    const scrollLeft = Math.round(2.5 * DEFAULT_COL_WIDTH);
    const scrollTop = Math.round(2.5 * DEFAULT_ROW_HEIGHT);
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.scrollLeft = ${scrollLeft};
      grid.scrollTop = ${scrollTop};
      grid.dispatchEvent(new Event('scroll', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        return grid instanceof HTMLElement
          ? JSON.stringify({ left: grid.scrollLeft, top: grid.scrollTop })
          : '';
      })()`,
      JSON.stringify({ left: scrollLeft, top: scrollTop }),
    );

    await waitForExpression(
      view,
      `(() => {
        const verticalDivider = document.querySelector('[data-testid="freeze-pane-vertical-divider"]');
        const horizontalDivider = document.querySelector('[data-testid="freeze-pane-horizontal-divider"]');
        const horizontalEdge = document.querySelector('[data-border-edge-key="h:7:4"]');
        const verticalEdge = document.querySelector('[data-border-edge-key="v:5:5"]');
        if (
          !(verticalDivider instanceof HTMLElement)
          || !(horizontalDivider instanceof HTMLElement)
        ) {
          return 'missing';
        }
        if (!(horizontalEdge instanceof HTMLElement) && !(verticalEdge instanceof HTMLElement)) {
          return JSON.stringify({ horizontalClipped: true, verticalClipped: true });
        }

        const verticalDividerRect = verticalDivider.getBoundingClientRect();
        const horizontalDividerRect = horizontalDivider.getBoundingClientRect();
        const horizontalEdgeRect = horizontalEdge instanceof HTMLElement ? horizontalEdge.getBoundingClientRect() : null;
        const verticalEdgeRect = verticalEdge instanceof HTMLElement ? verticalEdge.getBoundingClientRect() : null;

        return JSON.stringify({
          horizontalClipped: !horizontalEdgeRect || horizontalEdgeRect.left >= verticalDividerRect.left - 1,
          verticalClipped: !verticalEdgeRect || verticalEdgeRect.top >= horizontalDividerRect.top - 1,
        });
      })()`,
      JSON.stringify({ horizontalClipped: true, verticalClipped: true }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-freeze-pane-border-clip-failure");
    throw new Error(
      `Bun WebView freeze pane border clipping test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps frozen panes interactive after scrolling in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1287,
    height: 945,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await view.evaluate(`(() => {
      localStorage.removeItem('msheet-data');
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
    })()`);
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );

    await view.evaluate(`(async () => {
      const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
      const store = useSpreadsheetStore.getState();
      store.setActiveCell({ row: 2, col: 1 });
      store.freezePanesAtActiveCell();
    })()`);
    await waitForExpression(
      view,
      `(async () => {
        const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
        const sheet = useSpreadsheetStore.getState().getActiveSheet();
        return JSON.stringify({
          rows: sheet.frozenRows,
          cols: sheet.frozenColumns,
        });
      })()`,
      JSON.stringify({ rows: 2, cols: 1 }),
    );
    await waitForExpression(
      view,
      `String(
        !!document.querySelector('[data-testid="freeze-pane-vertical-divider"]')
        && !!document.querySelector('[data-testid="freeze-pane-horizontal-divider"]')
      )`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const frozenColumn = document.querySelector('[data-testid="column-header-cell-0"]');
        const bodyColumn = document.querySelector('[data-testid="column-header-cell-1"]');
        const frozenRow = document.querySelector('[data-testid="row-header-cell-1"]');
        const bodyRow = document.querySelector('[data-testid="row-header-cell-2"]');
        if (
          !(frozenColumn instanceof HTMLElement)
          || !(bodyColumn instanceof HTMLElement)
          || !(frozenRow instanceof HTMLElement)
          || !(bodyRow instanceof HTMLElement)
        ) {
          return 'missing';
        }

        const frozenColumnRect = frozenColumn.getBoundingClientRect();
        const bodyColumnRect = bodyColumn.getBoundingClientRect();
        const frozenRowRect = frozenRow.getBoundingClientRect();
        const bodyRowRect = bodyRow.getBoundingClientRect();

        return JSON.stringify({
          columnsAbut: Math.abs(frozenColumnRect.right - bodyColumnRect.left) <= 1,
          rowsAbut: Math.abs(frozenRowRect.bottom - bodyRowRect.top) <= 1,
        });
      })()`,
      JSON.stringify({ columnsAbut: true, rowsAbut: true }),
    );
    await view.evaluate(`(async () => {
      const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
      useSpreadsheetStore.getState().setActiveCell({ row: 0, col: 0 });
    })()`);
    await waitForActiveCellLabel(view, "A1");

    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      grid.scrollLeft = ${4 * DEFAULT_COL_WIDTH};
      grid.scrollTop = ${5 * DEFAULT_ROW_HEIGHT};
      grid.dispatchEvent(new Event('scroll', { bubbles: true }));
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        return grid instanceof HTMLElement
          ? JSON.stringify({ left: grid.scrollLeft, top: grid.scrollTop })
          : '';
      })()`,
      JSON.stringify({ left: 4 * DEFAULT_COL_WIDTH, top: 5 * DEFAULT_ROW_HEIGHT }),
    );

    await clickCellThroughGridPointerHandler(view, 7, 5, 1);
    await waitForActiveCellLabel(view, "F8");

    await clickCellThroughGridPointerHandler(view, 0, 0, 2);
    await waitForActiveCellLabel(view, "A1");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-freeze-panes-hit-test-failure");
    throw new Error(
      `Bun WebView freeze panes hit-test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps frozen panes visually pinned before scroll event handling", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1287,
    height: 945,
    dataStore: "ephemeral",
  });

  try {
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await view.evaluate(`(() => {
      localStorage.removeItem('msheet-data');
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
    })()`);
    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );

    await view.evaluate(`(async () => {
      const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
      const store = useSpreadsheetStore.getState();
      store.setActiveCell({ row: 2, col: 1 });
      store.freezePanesAtActiveCell();
    })()`);
    await waitForExpression(
      view,
      `String(
        !!document.querySelector('[data-testid="freeze-pane-vertical-divider"]')
        && !!document.querySelector('[data-testid="freeze-pane-horizontal-divider"]')
      )`,
      "true",
    );
    await waitForGridLayoutReady(view);

    const scrollLeft = 4 * DEFAULT_COL_WIDTH;
    const scrollTop = 5 * DEFAULT_ROW_HEIGHT;
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        const frozenColumn = document.querySelector('[data-testid="column-header-cell-0"]');
        const frozenRow = document.querySelector('[data-testid="row-header-cell-1"]');
        const selectionOutline = document.querySelector('[data-testid="selection-outline"]');
        const verticalDivider = document.querySelector('[data-testid="freeze-pane-vertical-divider"]');
        const horizontalDivider = document.querySelector('[data-testid="freeze-pane-horizontal-divider"]');
        if (
          !(grid instanceof HTMLElement)
          || !(frozenColumn instanceof HTMLElement)
          || !(frozenRow instanceof HTMLElement)
          || !(selectionOutline instanceof HTMLElement)
          || !(verticalDivider instanceof HTMLElement)
          || !(horizontalDivider instanceof HTMLElement)
        ) {
          return 'missing';
        }

        const before = {
          frozenColumnLeft: frozenColumn.getBoundingClientRect().left,
          frozenRowTop: frozenRow.getBoundingClientRect().top,
          selectionLeft: selectionOutline.getBoundingClientRect().left,
          selectionTop: selectionOutline.getBoundingClientRect().top,
          verticalDividerLeft: verticalDivider.getBoundingClientRect().left,
          horizontalDividerTop: horizontalDivider.getBoundingClientRect().top,
        };

        grid.scrollLeft = ${scrollLeft};
        grid.scrollTop = ${scrollTop};

        const after = {
          frozenColumnLeft: frozenColumn.getBoundingClientRect().left,
          frozenRowTop: frozenRow.getBoundingClientRect().top,
          selectionLeft: selectionOutline.getBoundingClientRect().left,
          selectionTop: selectionOutline.getBoundingClientRect().top,
          verticalDividerLeft: verticalDivider.getBoundingClientRect().left,
          horizontalDividerTop: horizontalDivider.getBoundingClientRect().top,
        };

        return JSON.stringify({
          columnPinned: Math.abs(after.frozenColumnLeft - before.frozenColumnLeft) <= 1,
          rowPinned: Math.abs(after.frozenRowTop - before.frozenRowTop) <= 1,
          selectionPinned: Math.abs(after.selectionLeft - before.selectionLeft) <= 1
            && Math.abs(after.selectionTop - before.selectionTop) <= 1,
          verticalDividerPinned: Math.abs(after.verticalDividerLeft - before.verticalDividerLeft) <= 1,
          horizontalDividerPinned: Math.abs(after.horizontalDividerTop - before.horizontalDividerTop) <= 1,
        });
      })()`,
      JSON.stringify({
        columnPinned: true,
        rowPinned: true,
        selectionPinned: true,
        verticalDividerPinned: true,
        horizontalDividerPinned: true,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-freeze-pane-scroll-pinning-failure");
    throw new Error(
      `Bun WebView freeze pane scroll pinning test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps frozen border overlays visually pinned before scroll event handling", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1287,
    height: 945,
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
            cells: {},
            borderEdges: {
              'h:1:0': {
                start: {
                  style: { color: '#111827', width: 4, lineStyle: 'solid' },
                  order: 1,
                },
              },
              'v:1:1': {
                start: {
                  style: { color: '#111827', width: 4, lineStyle: 'solid' },
                  order: 2,
                },
              },
            },
            frozenRows: 2,
            frozenColumns: 2,
            merges: {},
            columnWidths: {},
            rowHeights: {},
            hiddenColumns: {},
            hiddenRows: {},
          },
        },
        sheetOrder: ['sheet_1'],
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(
        !!document.querySelector('[data-border-edge-key="h:1:0"]')
        && !!document.querySelector('[data-border-edge-key="v:1:1"]')
      )`,
      "true",
    );
    await waitForGridLayoutReady(view);

    const scrollLeft = 4 * DEFAULT_COL_WIDTH;
    const scrollTop = 5 * DEFAULT_ROW_HEIGHT;
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        const horizontalEdge = document.querySelector('[data-border-edge-key="h:1:0"]');
        const verticalEdge = document.querySelector('[data-border-edge-key="v:1:1"]');
        if (
          !(grid instanceof HTMLElement)
          || !(horizontalEdge instanceof HTMLElement)
          || !(verticalEdge instanceof HTMLElement)
        ) {
          return 'missing';
        }

        const before = {
          horizontalTop: horizontalEdge.getBoundingClientRect().top,
          verticalLeft: verticalEdge.getBoundingClientRect().left,
        };

        grid.scrollLeft = ${scrollLeft};
        grid.scrollTop = ${scrollTop};

        const after = {
          horizontalTop: horizontalEdge.getBoundingClientRect().top,
          verticalLeft: verticalEdge.getBoundingClientRect().left,
        };

        return JSON.stringify({
          horizontalPinned: Math.abs(after.horizontalTop - before.horizontalTop) <= 1,
          verticalPinned: Math.abs(after.verticalLeft - before.verticalLeft) <= 1,
        });
      })()`,
      JSON.stringify({
        horizontalPinned: true,
        verticalPinned: true,
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-freeze-pane-border-scroll-pinning-failure");
    throw new Error(
      `Bun WebView freeze pane border scroll pinning test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("resolves collapsed hidden-column borders from the visible owner in a real browser", async () => {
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
            cells: {},
            borderEdges: {
              'v:3:1': {
                start: {
                  style: { color: '#111827', width: 1, lineStyle: 'solid' },
                  order: 1,
                },
              },
            },
            merges: {},
            columnWidths: {},
            rowHeights: {},
            hiddenColumns: { 2: true },
            hiddenRows: {},
          },
        },
        sheetOrder: ['sheet_1'],
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-border-edge-key="v:3:1"]'))`,
      "false",
    );

    await view.evaluate(`(() => {
      localStorage.setItem('msheet-ui-settings', JSON.stringify({ displayLanguage: 'en' }));
      localStorage.setItem('msheet-data', JSON.stringify({
        sheets: {
          sheet_1: {
            id: 'sheet_1',
            name: 'Sheet1',
            cells: {},
            borderEdges: {
              'v:3:1': {
                end: {
                  style: { color: '#111827', width: 1, lineStyle: 'solid' },
                  order: 1,
                },
              },
            },
            merges: {},
            columnWidths: {},
            rowHeights: {},
            hiddenColumns: { 2: true },
            hiddenRows: {},
          },
        },
        sheetOrder: ['sheet_1'],
      }));
    })()`);

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-surface"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const edge = document.querySelector('[data-border-edge-key="v:3:1"]');
        if (!(edge instanceof HTMLElement)) {
          return 'missing';
        }

        return edge.style.backgroundColor || 'none';
      })()`,
      "rgb(17, 24, 39)",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-hidden-column-border-ownership-failure");
    throw new Error(
      `Bun WebView hidden-column border ownership test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
