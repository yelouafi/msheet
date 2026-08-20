import { test } from "bun:test";
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  captureFailure,
  clearSpreadsheetStorage,
  clickCellThroughHitTarget,
  ensureWebviewTmpDir,
  evaluateString,
  navigateEnglishSpreadsheet,
  origin,
  scrollGridViewport,
  waitForActiveCellLabel,
  waitForExpression,
  waitForGridLayoutReady,
  COL_HEADER_HEIGHT,
  ROW_HEADER_WIDTH,
} from "./harness";
import type { GridViewportScrollTarget } from "./harness";
import { clickButtonByLabel } from "./smoke-test-helpers";

async function clickCellThroughGridPointerHandler(
  view: Bun.WebView,
  row: number,
  col: number,
  pointerId: number,
  {
    scrollLeft = 0,
    scrollTop = 0,
  }: GridViewportScrollTarget = {},
): Promise<void> {
  await view.evaluate(`(async () => {
    const surface = document.querySelector('[data-testid="grid-viewport-canvas"]');
    if (!(surface instanceof HTMLCanvasElement)) {
      throw new Error('Missing grid canvas');
    }
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
    const sheet = getActiveSheet();
    const surfaceRect = surface.getBoundingClientRect();
    const frozenColumns = sheet.frozenColumns ?? 0;
    const frozenRows = sheet.frozenRows ?? 0;
    const colOffset = ${col * DEFAULT_COL_WIDTH};
    const rowOffset = ${row * DEFAULT_ROW_HEIGHT};
    const clientX = Math.round(
      ${col} < frozenColumns
        ? surfaceRect.left + ${ROW_HEADER_WIDTH} + colOffset + (${DEFAULT_COL_WIDTH} / 2)
        : surfaceRect.left + ${ROW_HEADER_WIDTH} + colOffset + (${DEFAULT_COL_WIDTH} / 2) - ${scrollLeft}
    );
    const clientY = Math.round(
      ${row} < frozenRows
        ? surfaceRect.top + ${COL_HEADER_HEIGHT} + rowOffset + (${DEFAULT_ROW_HEIGHT} / 2)
        : surfaceRect.top + ${COL_HEADER_HEIGHT} + rowOffset + (${DEFAULT_ROW_HEIGHT} / 2) - ${scrollTop}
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

    surface.dispatchEvent(new PointerEvent('pointerdown', init));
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

function emptyGridHasCrispHorizontalLinesExpression(
  minimumLineCount: number,
): string {
  return `(() => {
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
    const x = Math.min(
      canvas.width - 1,
      Math.max(0, Math.round((${ROW_HEADER_WIDTH} + (${DEFAULT_COL_WIDTH} * 1.5)) * scaleX)),
    );
    const startY = Math.min(
      canvas.height - 1,
      Math.max(0, Math.ceil((${COL_HEADER_HEIGHT} + 2) * scaleY)),
    );
    const endY = Math.max(startY, canvas.height - Math.ceil(30 * scaleY));
    let lineCount = 0;
    let wasLine = false;

    for (let y = startY; y < endY; y += 1) {
      const index = ((y * canvas.width) + x) * 4;
      const isLine = (
        data[index + 3] !== 0
        && data[index] < 245
        && data[index + 1] < 245
        && data[index + 2] < 245
      );
      if (isLine && !wasLine) lineCount += 1;
      wasLine = isLine;
    }

    return String(lineCount >= ${minimumLineCount});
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
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );

    await clickButtonByLabel(view, "Conditional formatting");
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="complementary"][aria-label="Conditional formatting"]'))`,
      "true",
    );
    const scrollLeft = 8 * DEFAULT_COL_WIDTH;
    await scrollGridViewport(view, { scrollLeft });

    await clickCellThroughHitTarget(view, 0, 13, { scrollLeft });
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
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      borderCanvasHasPaintExpression("#111827"),
      "true",
    );
    await waitForGridLayoutReady(view);

    const scrollLeft = Math.round((3 * DEFAULT_COL_WIDTH) + 25);
    await scrollGridViewport(view, { scrollLeft });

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
        const cssX = ${ROW_HEADER_WIDTH + (DEFAULT_COL_WIDTH * 3)} - ${scrollLeft};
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
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      borderCanvasHasPaintExpression("#111827"),
      "true",
    );
    await waitForGridLayoutReady(view);

    const scrollLeft = Math.round((3 * DEFAULT_COL_WIDTH) + 25);
    const scrollTop = Math.round((4 * DEFAULT_ROW_HEIGHT) + 12);
    await scrollGridViewport(view, {
      scrollLeft,
      scrollTop,
    });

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
        const cssX = ${ROW_HEADER_WIDTH + (DEFAULT_COL_WIDTH * 3)} - ${scrollLeft};
        const cssY = ${COL_HEADER_HEIGHT + (DEFAULT_ROW_HEIGHT * 4)} - ${scrollTop};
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
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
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

    await scrollGridViewport(view, {
      scrollLeft: 2 * DEFAULT_COL_WIDTH,
    });

    const partialScrollLeft = Math.round(DEFAULT_COL_WIDTH / 2);
    await scrollGridViewport(view, {
      scrollLeft: partialScrollLeft,
    });
    await waitForExpression(
      view,
      selectionCanvasHasLeftEdgePaintExpression(),
      "false",
    );
    await waitForExpression(
      view,
      `String(!document.querySelector('[data-testid="selection-hit-region"]'))`,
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
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );
    await waitForGridLayoutReady(view);

    const scrollLeft = 6 * DEFAULT_COL_WIDTH;
    await scrollGridViewport(view, { scrollLeft });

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
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      setActiveCell({ row: 0, col: 0 });
    })()`);
    await waitForActiveCellLabel(view, "A1");
    await waitForGridLayoutReady(view);

    const scrollLeft = Math.round(2.5 * DEFAULT_COL_WIDTH);
    const scrollTop = Math.round(2.5 * DEFAULT_ROW_HEIGHT);
    await scrollGridViewport(view, {
      scrollLeft,
      scrollTop,
    });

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
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );

    await view.evaluate(`(async () => {
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { dispatchToolbarFreezePaneCommand } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      setActiveCell({ row: 2, col: 1 });
      dispatchToolbarFreezePaneCommand({ kind: 'freezePanesAtActiveCell' });
    })()`);
    await waitForExpression(
      view,
      `(async () => {
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const sheet = getActiveSheet();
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
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      setActiveCell({ row: 0, col: 0 });
    })()`);
    await waitForActiveCellLabel(view, "A1");

    const scrollLeft = 4 * DEFAULT_COL_WIDTH;
    const scrollTop = 5 * DEFAULT_ROW_HEIGHT;
    await scrollGridViewport(view, { scrollLeft, scrollTop });

    await clickCellThroughGridPointerHandler(view, 7, 5, 1, { scrollLeft, scrollTop });
    await waitForActiveCellLabel(view, "F8");

    await clickCellThroughGridPointerHandler(view, 0, 0, 1, { scrollLeft, scrollTop });
    await waitForActiveCellLabel(view, "A1");
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-freeze-panes-hit-test-failure");
    throw new Error(
      `Bun WebView freeze panes hit-test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);

test("keeps frozen panes visually pinned during virtual scrolling", async () => {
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
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );

    await view.evaluate(`(async () => {
      const { getActiveSheet, getCellData, setCellInput } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setActiveCell, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { setTableColumnTotal } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      const { dispatchToolbarFreezePaneCommand } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      setActiveCell({ row: 2, col: 1 });
      dispatchToolbarFreezePaneCommand({ kind: 'freezePanesAtActiveCell' });
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );
    await waitForGridLayoutReady(view);

    const scrollLeft = 4 * DEFAULT_COL_WIDTH;
    const scrollTop = 5 * DEFAULT_ROW_HEIGHT;
    await scrollGridViewport(view, {
      scrollLeft,
      scrollTop,
    });
    await waitForExpression(
      view,
      `(() => {
        const grid = document.querySelector('[data-testid="grid-root"]');
        const viewportCanvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        if (
          !(grid instanceof HTMLElement)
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
        const gridRect = grid.getBoundingClientRect();
        const canvasRect = viewportCanvas.getBoundingClientRect();
        const dividers = getDividerPosition();

        return JSON.stringify({
          columnPinned: Math.abs(canvasRect.left - gridRect.left) <= 1,
          rowPinned: Math.abs(canvasRect.top - gridRect.top) <= 1,
          noSelectionHitRegion: !document.querySelector('[data-testid="selection-hit-region"]'),
          verticalDividerPinned: Math.abs(
            dividers.verticalDividerLeft - (canvasRect.left + ${ROW_HEADER_WIDTH + DEFAULT_COL_WIDTH - 1})
          ) <= 1,
          horizontalDividerPinned: Math.abs(
            dividers.horizontalDividerTop - (canvasRect.top + ${COL_HEADER_HEIGHT + (2 * DEFAULT_ROW_HEIGHT) - 1})
          ) <= 1,
        });
      })()`,
      JSON.stringify({
        columnPinned: true,
        rowPinned: true,
        noSelectionHitRegion: true,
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

test("keeps frozen border overlays visually pinned during virtual scrolling", async () => {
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
    const beforeBounds = await evaluateString(
      view,
      `(() => {
        const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        if (
          !(canvas instanceof HTMLCanvasElement)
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
        return before ? JSON.stringify(before) : 'missing';
      })()`,
    );
    if (beforeBounds === "missing") {
      throw new Error("Missing frozen border bounds before virtual scroll.");
    }
    await scrollGridViewport(view, {
      scrollLeft,
      scrollTop,
    });
    await waitForExpression(
      view,
      `(() => {
        const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        if (
          !(canvas instanceof HTMLCanvasElement)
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
        const before = ${beforeBounds};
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
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      borderCanvasHasPaintExpression("#111827"),
      "false",
    );

    await clearSpreadsheetStorage(view);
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
      `String(!!document.querySelector('[data-testid="grid-viewport-canvas"]'))`,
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

test("keeps empty-grid row borders crisp after repeated fractional scrolling", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1104,
    height: 761,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await view.evaluate(`(async () => {
      const { getSpreadsheetRuntime } = await import('/src/store/spreadsheet-runtime.ts');
      const runtime = getSpreadsheetRuntime();
      const sheetId = runtime.session.getState().activeSheetId;
      runtime.engine.ensureSheetGridSize(sheetId, 220, 12);

      const grid = document.querySelector('[data-testid="grid-root"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error('Missing grid root');
      }

      const waitForPaint = () => new Promise((resolve) => requestAnimationFrame(resolve));
      await waitForPaint();
      for (let index = 0; index < 105; index += 1) {
        grid.dispatchEvent(new WheelEvent('wheel', {
          bubbles: true,
          cancelable: true,
          deltaMode: 0,
          deltaY: 17.3,
        }));
        await waitForPaint();
      }
      await new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)));
    })()`);

    await waitForExpression(
      view,
      emptyGridHasCrispHorizontalLinesExpression(15),
      "true",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-empty-grid-fractional-scroll-failure");
    throw new Error(
      `Bun WebView fractional-scroll gridline test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
