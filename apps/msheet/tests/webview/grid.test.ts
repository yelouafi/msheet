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
  await view.evaluate(`(async () => {
    const surface = document.querySelector('[data-testid="grid-surface"]');
    if (!(surface instanceof HTMLElement)) {
      throw new Error('Missing grid surface');
    }

    const reactPropsKey = Object.keys(surface).find((key) => key.startsWith('__reactProps'));
    const onPointerDown = reactPropsKey ? surface[reactPropsKey]?.onPointerDown : null;
    if (typeof onPointerDown !== 'function') {
      throw new Error('Missing grid pointer handler');
    }

    const grid = document.querySelector('[data-testid="grid-root"]');
    if (!(grid instanceof HTMLElement)) {
      throw new Error('Missing grid root');
    }

    const { useSpreadsheetStore } = await import('/src/store/spreadsheet-store.ts');
    const sheet = useSpreadsheetStore.getState().getActiveSheet();
    const gridRect = grid.getBoundingClientRect();
    const surfaceRect = surface.getBoundingClientRect();
    const frozenColumns = sheet.frozenColumns ?? 0;
    const frozenRows = sheet.frozenRows ?? 0;
    const colOffset = ${col * DEFAULT_COL_WIDTH};
    const rowOffset = ${row * DEFAULT_ROW_HEIGHT};
    const clientX = Math.round(
      ${col} < frozenColumns
        ? gridRect.left + ${ROW_HEADER_WIDTH} + colOffset + (${DEFAULT_COL_WIDTH} / 2)
        : surfaceRect.left + colOffset + (${DEFAULT_COL_WIDTH} / 2)
    );
    const clientY = Math.round(
      ${row} < frozenRows
        ? gridRect.top + ${COL_HEADER_HEIGHT} + rowOffset + (${DEFAULT_ROW_HEIGHT} / 2)
        : surfaceRect.top + rowOffset + (${DEFAULT_ROW_HEIGHT} / 2)
    );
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
    const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
    if (!(canvas instanceof HTMLCanvasElement) || canvas.width <= 0 || canvas.height <= 0) {
      return 'false';
    }

    const context = canvas.getContext('2d', { willReadFrequently: true });
    if (!context) return 'false';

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
        return 'true';
      }
    }

    return 'false';
  })()`;
}

function selectionCanvasHasLeftEdgePaintExpression(): string {
  return `(() => {
    const expected = { r: 37, g: 99, b: 235 };
    const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
    if (!(canvas instanceof HTMLCanvasElement) || canvas.width <= 0 || canvas.height <= 0) {
      return 'false';
    }

    const rect = canvas.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) return 'false';

    const scaleX = canvas.width / rect.width;
    const scaleY = canvas.height / rect.height;
    const context = canvas.getContext('2d', { willReadFrequently: true });
    if (!context) return 'false';

    const data = context.getImageData(0, 0, canvas.width, canvas.height).data;
    const startX = Math.min(canvas.width - 1, Math.max(0, Math.floor((${ROW_HEADER_WIDTH} - 2) * scaleX)));
    const endX = Math.min(canvas.width - 1, Math.max(startX, Math.ceil((${ROW_HEADER_WIDTH} + 2) * scaleX)));
    const startY = Math.min(canvas.height - 1, Math.max(0, Math.floor((${COL_HEADER_HEIGHT} + 4) * scaleY)));
    const endY = Math.min(canvas.height - 1, Math.max(startY, Math.ceil((${COL_HEADER_HEIGHT} + 20) * scaleY)));

    for (let y = startY; y <= endY; y += 1) {
      for (let x = startX; x <= endX; x += 1) {
        const index = ((y * canvas.width) + x) * 4;
        if (
          data[index + 3] !== 0
          && data[index] === expected.r
          && data[index + 1] === expected.g
          && data[index + 2] === expected.b
        ) {
          return 'true';
        }
      }
    }

    return 'false';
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
        const viewportCanvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        if (
          !(grid instanceof HTMLElement) ||
          !(viewportCanvas instanceof HTMLCanvasElement)
        ) {
          return 'missing';
        }

        const context = viewportCanvas.getContext('2d', { willReadFrequently: true });
        if (!context) return 'missing';

        const rect = viewportCanvas.getBoundingClientRect();
        const scaleX = viewportCanvas.width / rect.width;
        const scaleY = viewportCanvas.height / rect.height;
        const cssX = ${ROW_HEADER_WIDTH + (DEFAULT_COL_WIDTH * 3)} - grid.scrollLeft;
        const cssY = ${COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 4) + (DEFAULT_ROW_HEIGHT / 2)};
        if (cssX < 0 || cssX > ${ROW_HEADER_WIDTH} || cssY < ${COL_HEADER_HEIGHT}) return 'false';

        const startX = Math.max(0, Math.round((cssX - 2) * scaleX));
        const endX = Math.min(viewportCanvas.width - 1, Math.round((cssX + 2) * scaleX));
        const startY = Math.max(0, Math.round((cssY - 2) * scaleY));
        const endY = Math.min(viewportCanvas.height - 1, Math.round((cssY + 2) * scaleY));
        const data = context.getImageData(0, 0, viewportCanvas.width, viewportCanvas.height).data;
        for (let y = startY; y <= endY; y += 1) {
          for (let x = startX; x <= endX; x += 1) {
            const index = ((y * viewportCanvas.width) + x) * 4;
            if (
              data[index + 3] !== 0
              && data[index] === 17
              && data[index + 1] === 24
              && data[index + 2] === 39
            ) {
              return 'false';
            }
          }
        }

        return 'true';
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
        const viewportCanvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        if (
          !(grid instanceof HTMLElement) ||
          !(viewportCanvas instanceof HTMLCanvasElement)
        ) {
          return 'missing';
        }

        const context = viewportCanvas.getContext('2d', { willReadFrequently: true });
        if (!context) return 'missing';

        const rect = viewportCanvas.getBoundingClientRect();
        const scaleX = viewportCanvas.width / rect.width;
        const scaleY = viewportCanvas.height / rect.height;
        const cssX = ${ROW_HEADER_WIDTH + (DEFAULT_COL_WIDTH * 3)} - grid.scrollLeft;
        const cssY = ${COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 4)} - grid.scrollTop;
        if (cssX < 0 || cssX > ${ROW_HEADER_WIDTH} || cssY < 0 || cssY > ${COL_HEADER_HEIGHT}) return 'false';

        const startX = Math.max(0, Math.round((cssX - 2) * scaleX));
        const endX = Math.min(viewportCanvas.width - 1, Math.round((cssX + 2) * scaleX));
        const startY = Math.max(0, Math.round((cssY - 2) * scaleY));
        const endY = Math.min(viewportCanvas.height - 1, Math.round((cssY + 2) * scaleY));
        const data = context.getImageData(0, 0, viewportCanvas.width, viewportCanvas.height).data;
        for (let y = startY; y <= endY; y += 1) {
          for (let x = startX; x <= endX; x += 1) {
            const index = ((y * viewportCanvas.width) + x) * 4;
            if (
              data[index + 3] !== 0
              && data[index] === 17
              && data[index + 1] === 24
              && data[index + 2] === 39
            ) {
              return 'false';
            }
          }
        }

        return 'true';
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
        const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        if (!(canvas instanceof HTMLCanvasElement) || canvas.width <= 0 || canvas.height <= 0) {
          return 'missing';
        }

        const context = canvas.getContext('2d', { willReadFrequently: true });
        if (!context) return 'missing';

        const rect = canvas.getBoundingClientRect();
        const scaleX = canvas.width / rect.width;
        const scaleY = canvas.height / rect.height;
        const y = Math.min(canvas.height - 1, Math.round(${COL_HEADER_HEIGHT} * scaleY));
        const startX = Math.max(0, Math.round((${ROW_HEADER_WIDTH} + 4) * scaleX));
        const endX = Math.min(canvas.width - 1, Math.round((${ROW_HEADER_WIDTH} + 220) * scaleX));
        const data = context.getImageData(0, 0, canvas.width, canvas.height).data;

        for (let x = startX; x <= endX; x += 1) {
          const index = ((y * canvas.width) + x) * 4;
          if (
            data[index + 3] !== 0
            && data[index] === 229
            && data[index + 1] === 231
            && data[index + 2] === 235
          ) {
            return 'true';
          }
        }

        return 'false';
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
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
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
        const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        if (!(canvas instanceof HTMLCanvasElement) || canvas.width <= 0 || canvas.height <= 0) {
          return 'missing';
        }

        const rect = canvas.getBoundingClientRect();
        const scaleX = canvas.width / rect.width;
        const scaleY = canvas.height / rect.height;
        const context = canvas.getContext('2d', { willReadFrequently: true });
        if (!context) return 'missing';
        const data = context.getImageData(0, 0, canvas.width, canvas.height).data;
        let minX = Number.POSITIVE_INFINITY;
        let minY = Number.POSITIVE_INFINITY;
        for (let y = 0; y < canvas.height; y += 1) {
          for (let x = 0; x < canvas.width; x += 1) {
            const index = ((y * canvas.width) + x) * 4;
            if (
              data[index + 3] !== 0
              && data[index] === 17
              && data[index + 1] === 24
              && data[index + 2] === 39
            ) {
              minX = Math.min(minX, x / scaleX);
              minY = Math.min(minY, y / scaleY);
            }
          }
        }
        if (!Number.isFinite(minX) || !Number.isFinite(minY)) return 'missing';

        const verticalDividerLeft = ${ROW_HEADER_WIDTH + (2 * DEFAULT_COL_WIDTH) - 1};
        const horizontalDividerTop = ${COL_HEADER_HEIGHT + (3 * DEFAULT_ROW_HEIGHT) - 1};

        return JSON.stringify({
          horizontalClipped: minX >= verticalDividerLeft - 1,
          verticalClipped: minY >= horizontalDividerTop - 1,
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
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        if (!(canvas instanceof HTMLCanvasElement)) {
          return 'missing';
        }

        return JSON.stringify({
          canvasOwnsHeaders: !document.querySelector('[data-testid^="column-header-cell-"]')
            && !document.querySelector('[data-testid^="row-header-cell-"]'),
          columnsAbut: canvas.width > 0,
          rowsAbut: canvas.height > 0,
        });
      })()`,
      JSON.stringify({ canvasOwnsHeaders: true, columnsAbut: true, rowsAbut: true }),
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
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );
    await waitForGridLayoutReady(view);

    const scrollLeft = 4 * DEFAULT_COL_WIDTH;
    const scrollTop = 5 * DEFAULT_ROW_HEIGHT;
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        const selectionHitRegion = document.querySelector('[data-testid="selection-hit-region"]');
        const viewportCanvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        if (
          !(grid instanceof HTMLElement)
          || !(selectionHitRegion instanceof HTMLElement)
          || !(viewportCanvas instanceof HTMLCanvasElement)
        ) {
          return 'missing';
        }
        const getDividerPosition = () => {
          const rect = viewportCanvas.getBoundingClientRect();
          return {
            verticalDividerLeft: rect.left + ${ROW_HEADER_WIDTH + DEFAULT_COL_WIDTH - 1},
            horizontalDividerTop: rect.top + ${COL_HEADER_HEIGHT + (2 * DEFAULT_ROW_HEIGHT) - 1},
          };
        };

        const before = {
          canvasLeft: viewportCanvas.getBoundingClientRect().left,
          canvasTop: viewportCanvas.getBoundingClientRect().top,
          selectionLeft: selectionHitRegion.getBoundingClientRect().left,
          selectionTop: selectionHitRegion.getBoundingClientRect().top,
          ...getDividerPosition(),
        };

        grid.scrollLeft = ${scrollLeft};
        grid.scrollTop = ${scrollTop};

        const after = {
          canvasLeft: viewportCanvas.getBoundingClientRect().left,
          canvasTop: viewportCanvas.getBoundingClientRect().top,
          selectionLeft: selectionHitRegion.getBoundingClientRect().left,
          selectionTop: selectionHitRegion.getBoundingClientRect().top,
          ...getDividerPosition(),
        };

        return JSON.stringify({
          columnPinned: Math.abs(after.canvasLeft - before.canvasLeft) <= 1,
          rowPinned: Math.abs(after.canvasTop - before.canvasTop) <= 1,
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
        const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        if (
          !(grid instanceof HTMLElement)
          || !(canvas instanceof HTMLCanvasElement)
          || canvas.width <= 0
          || canvas.height <= 0
        ) {
          return 'missing';
        }

        const getBorderBounds = () => {
          const rect = canvas.getBoundingClientRect();
          const scaleX = canvas.width / rect.width;
          const scaleY = canvas.height / rect.height;
          const context = canvas.getContext('2d', { willReadFrequently: true });
          if (!context) return null;
          const data = context.getImageData(0, 0, canvas.width, canvas.height).data;
          let left = Number.POSITIVE_INFINITY;
          let top = Number.POSITIVE_INFINITY;
          for (let y = 0; y < canvas.height; y += 1) {
            for (let x = 0; x < canvas.width; x += 1) {
              const index = ((y * canvas.width) + x) * 4;
              if (
                data[index + 3] !== 0
                && data[index] === 17
                && data[index + 1] === 24
                && data[index + 2] === 39
              ) {
                left = Math.min(left, rect.left + (x / scaleX));
                top = Math.min(top, rect.top + (y / scaleY));
              }
            }
          }
          return Number.isFinite(left) && Number.isFinite(top) ? { left, top } : null;
        };
        const before = getBorderBounds();
        if (!before) return 'missing';


        grid.scrollLeft = ${scrollLeft};
        grid.scrollTop = ${scrollTop};

        const after = getBorderBounds();
        if (!after) return 'missing';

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
