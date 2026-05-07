import { test } from "bun:test";
import {
  DEFAULT_COL_WIDTH,
  captureFailure,
  clickCellThroughHitTarget,
  ensureWebviewTmpDir,
  origin,
  waitForActiveCellLabel,
  waitForExpression,
} from "./harness";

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
