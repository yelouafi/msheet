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
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "../../src/ui/layout/grid-constants";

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

function borderCanvasHasPaintExpression(color?: string): string {
  return `(() => {
    const expected = ${JSON.stringify(color ?? "")};
    const expectedRgb = expected
      ? {
          r: Number.parseInt(expected.slice(1, 3), 16),
          g: Number.parseInt(expected.slice(3, 5), 16),
          b: Number.parseInt(expected.slice(5, 7), 16),
        }
      : null;
    return String(Array.from(document.querySelectorAll('[data-testid="border-overlay-canvas"]')).some((canvas) => {
      if (!(canvas instanceof HTMLCanvasElement) || canvas.width <= 0 || canvas.height <= 0) {
        return false;
      }

      const context = canvas.getContext('2d', { willReadFrequently: true });
      if (!context) return false;

      const data = context.getImageData(0, 0, canvas.width, canvas.height).data;
      for (let index = 0; index < data.length; index += 4) {
        if (data[index + 3] === 0) continue;
        if (
          !expectedRgb
          || (
            data[index] === expectedRgb.r
            && data[index + 1] === expectedRgb.g
            && data[index + 2] === expectedRgb.b
          )
        ) {
          return true;
        }
      }

      return false;
    }));
  })()`;
}

function selectionCanvasHasLeftEdgePaintExpression(): string {
  return `(() => {
    const expected = { r: 37, g: 99, b: 235 };
    return String(Array.from(document.querySelectorAll('[data-testid="selection-overlay-canvas"]')).some((canvas) => {
      if (!(canvas instanceof HTMLCanvasElement) || canvas.width <= 0 || canvas.height <= 0) {
        return false;
      }

      const rect = canvas.getBoundingClientRect();
      if (rect.width <= 0 || rect.height <= 0) return false;

      const scaleX = canvas.width / rect.width;
      const scaleY = canvas.height / rect.height;
      const context = canvas.getContext('2d', { willReadFrequently: true });
      if (!context) return false;

      const data = context.getImageData(0, 0, canvas.width, canvas.height).data;
      const maxX = Math.min(canvas.width - 1, Math.max(0, Math.ceil(2 * scaleX)));
      const startY = Math.min(canvas.height - 1, Math.max(0, Math.floor(4 * scaleY)));
      const endY = Math.min(canvas.height - 1, Math.max(startY, Math.ceil(20 * scaleY)));

      for (let y = startY; y <= endY; y += 1) {
        for (let x = 0; x <= maxX; x += 1) {
          const index = ((y * canvas.width) + x) * 4;
          if (
            data[index + 3] !== 0
            && data[index] === expected.r
            && data[index + 1] === expected.g
            && data[index + 2] === expected.b
          ) {
            return true;
          }
        }
      }

      return false;
    }));
  })()`;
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
      borderCanvasHasPaintExpression("#111827"),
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
        const grid = document.querySelector('[data-testid="grid-root"]');
        const rowHeader = document.querySelector('[data-testid="row-header-cell-4"]');
        const borderCanvases = Array.from(document.querySelectorAll('[data-testid="border-overlay-canvas"]'));
        if (
          !(grid instanceof HTMLElement) ||
          !(rowHeader instanceof HTMLElement)
          || borderCanvases.some((canvas) => !(canvas instanceof HTMLCanvasElement))
        ) {
          return 'missing';
        }

        for (const canvas of borderCanvases) {
          if (canvas instanceof HTMLCanvasElement) {
            canvas.style.pointerEvents = 'auto';
          }
        }

        const gridRect = grid.getBoundingClientRect();
        const rowHeaderRect = rowHeader.getBoundingClientRect();
        const clientX = Math.round(gridRect.left + ${ROW_HEADER_WIDTH + (DEFAULT_COL_WIDTH * 3)} - grid.scrollLeft);
        const clientY = Math.round(rowHeaderRect.top + (rowHeaderRect.height / 2));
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
      borderCanvasHasPaintExpression("#111827"),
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
        const grid = document.querySelector('[data-testid="grid-root"]');
        const corner = document.querySelector('[data-testid="corner-header-hitbox"]');
        const borderCanvases = Array.from(document.querySelectorAll('[data-testid="border-overlay-canvas"]'));
        if (
          !(grid instanceof HTMLElement) ||
          !(corner instanceof HTMLElement)
          || borderCanvases.some((canvas) => !(canvas instanceof HTMLCanvasElement))
        ) {
          return 'missing';
        }

        for (const canvas of borderCanvases) {
          if (canvas instanceof HTMLCanvasElement) {
            canvas.style.pointerEvents = 'auto';
          }
        }

        const gridRect = grid.getBoundingClientRect();
        const cornerRect = corner.getBoundingClientRect();
        const clientX = Math.round(gridRect.left + ${ROW_HEADER_WIDTH + (DEFAULT_COL_WIDTH * 3)} - grid.scrollLeft);
        const clientY = Math.round(gridRect.top + ${COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 4)} - grid.scrollTop);
        const hit = document.elementFromPoint(clientX, clientY);
        const hitTestId = hit instanceof Element
          ? hit.closest('[data-testid]')?.getAttribute('data-testid') ?? ''
          : '';

        return String(
            clientX >= cornerRect.left
            && clientX <= cornerRect.right
            && clientY >= cornerRect.top
            && clientY <= cornerRect.bottom
            && hitTestId === 'corner-header-hitbox'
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
      selectionCanvasHasLeftEdgePaintExpression(),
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
      selectionCanvasHasLeftEdgePaintExpression(),
      "false",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="selection-hit-region"]'))`,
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
        const borderCanvases = Array.from(document.querySelectorAll('[data-testid="border-overlay-canvas"]'));
        if (
          !(verticalDivider instanceof HTMLElement)
          || !(horizontalDivider instanceof HTMLElement)
          || borderCanvases.some((canvas) => !(canvas instanceof HTMLCanvasElement))
        ) {
          return 'missing';
        }

        const hasPaint = (canvas) => {
          if (!(canvas instanceof HTMLCanvasElement) || canvas.width <= 0 || canvas.height <= 0) {
            return false;
          }
          const context = canvas.getContext('2d', { willReadFrequently: true });
          if (!context) return false;
          const data = context.getImageData(0, 0, canvas.width, canvas.height).data;
          for (let index = 0; index < data.length; index += 4) {
            if (data[index + 3] !== 0) return true;
          }
          return false;
        };

        const paintedRects = borderCanvases
          .filter((canvas) => hasPaint(canvas))
          .map((canvas) => canvas.getBoundingClientRect());
        if (paintedRects.length === 0) {
          return 'missing';
        }

        const verticalDividerRect = verticalDivider.getBoundingClientRect();
        const horizontalDividerRect = horizontalDivider.getBoundingClientRect();

        return JSON.stringify({
          horizontalClipped: paintedRects.every((rect) => rect.left >= verticalDividerRect.left - 1),
          verticalClipped: paintedRects.every((rect) => rect.top >= horizontalDividerRect.top - 1),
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
        const selectionHitRegion = document.querySelector('[data-testid="selection-hit-region"]');
        const verticalDivider = document.querySelector('[data-testid="freeze-pane-vertical-divider"]');
        const horizontalDivider = document.querySelector('[data-testid="freeze-pane-horizontal-divider"]');
        if (
          !(grid instanceof HTMLElement)
          || !(frozenColumn instanceof HTMLElement)
          || !(frozenRow instanceof HTMLElement)
          || !(selectionHitRegion instanceof HTMLElement)
          || !(verticalDivider instanceof HTMLElement)
          || !(horizontalDivider instanceof HTMLElement)
        ) {
          return 'missing';
        }

        const before = {
          frozenColumnLeft: frozenColumn.getBoundingClientRect().left,
          frozenRowTop: frozenRow.getBoundingClientRect().top,
          selectionLeft: selectionHitRegion.getBoundingClientRect().left,
          selectionTop: selectionHitRegion.getBoundingClientRect().top,
          verticalDividerLeft: verticalDivider.getBoundingClientRect().left,
          horizontalDividerTop: horizontalDivider.getBoundingClientRect().top,
        };

        grid.scrollLeft = ${scrollLeft};
        grid.scrollTop = ${scrollTop};

        const after = {
          frozenColumnLeft: frozenColumn.getBoundingClientRect().left,
          frozenRowTop: frozenRow.getBoundingClientRect().top,
          selectionLeft: selectionHitRegion.getBoundingClientRect().left,
          selectionTop: selectionHitRegion.getBoundingClientRect().top,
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
      borderCanvasHasPaintExpression("#111827"),
      "true",
    );
    await waitForGridLayoutReady(view);

    const scrollLeft = 4 * DEFAULT_COL_WIDTH;
    const scrollTop = 5 * DEFAULT_ROW_HEIGHT;
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        const verticalDivider = document.querySelector('[data-testid="freeze-pane-vertical-divider"]');
        const horizontalDivider = document.querySelector('[data-testid="freeze-pane-horizontal-divider"]');
        const borderCanvases = Array.from(document.querySelectorAll('[data-testid="border-overlay-canvas"]'));
        if (
          !(grid instanceof HTMLElement)
          || !(verticalDivider instanceof HTMLElement)
          || !(horizontalDivider instanceof HTMLElement)
          || borderCanvases.some((canvas) => !(canvas instanceof HTMLCanvasElement))
        ) {
          return 'missing';
        }

        const hasPaint = (canvas) => {
          if (!(canvas instanceof HTMLCanvasElement) || canvas.width <= 0 || canvas.height <= 0) {
            return false;
          }
          const context = canvas.getContext('2d', { willReadFrequently: true });
          if (!context) return false;
          const data = context.getImageData(0, 0, canvas.width, canvas.height).data;
          for (let index = 0; index < data.length; index += 4) {
            if (data[index + 3] !== 0) return true;
          }
          return false;
        };
        const getPinnedBorderCanvasRect = () => {
          const verticalDividerRect = verticalDivider.getBoundingClientRect();
          const horizontalDividerRect = horizontalDivider.getBoundingClientRect();
          const canvas = borderCanvases.find((candidate) => {
            if (!(candidate instanceof HTMLCanvasElement) || !hasPaint(candidate)) return false;
            const rect = candidate.getBoundingClientRect();
            return rect.left < verticalDividerRect.left && rect.top < horizontalDividerRect.top;
          });
          return canvas instanceof HTMLCanvasElement ? canvas.getBoundingClientRect() : null;
        };
        const beforeRect = getPinnedBorderCanvasRect();
        if (!beforeRect) return 'missing';

        const before = {
          top: beforeRect.top,
          left: beforeRect.left,
        };

        grid.scrollLeft = ${scrollLeft};
        grid.scrollTop = ${scrollTop};

        const afterRect = getPinnedBorderCanvasRect();
        if (!afterRect) return 'missing';

        const after = {
          top: afterRect.top,
          left: afterRect.left,
        };

        return JSON.stringify({
          horizontalPinned: Math.abs(after.top - before.top) <= 1,
          verticalPinned: Math.abs(after.left - before.left) <= 1,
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
      borderCanvasHasPaintExpression("#111827"),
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
      borderCanvasHasPaintExpression("#111827"),
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-hidden-column-border-ownership-failure");
    throw new Error(
      `Bun WebView hidden-column border ownership test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
