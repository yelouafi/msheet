import {expect} from "bun:test";
import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openWorkbookBrowser} from "./workbook-browser";
import {DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT} from "@msheet/core/spreadsheet-defaults";
import {currentWorkbookId, runMenuCommand, settleOpenedWorkbook, type WorkbookReopenChoice} from "./workbook-test-controls";
const COL_HEADER_HEIGHT = 24, ROW_HEADER_WIDTH = 50;
type GridViewportScrollTarget = {scrollLeft?: number; scrollTop?: number};
const sheetId = "sheet-1";
let fixtureIndex = 0;
/** `reopen` answers File > Open when this view already holds an earlier fixture (they share the file name Grid.msheet). */
async function fixture(view: Bun.WebView, origin: string, commands: readonly WorkbookCommand[] = [], reopen?: WorkbookReopenChoice) {
  const ui = await openWorkbookBrowser(view, origin), name = `Grid fixture ${++fixtureIndex}`;
  const runtime = createWorkbookRuntime({rows: 220, cols: 40}, error => {throw error;});
  let bytes: Uint8Array;
  try {
    await runtime.execute({kind: "workbook.setSettings", settings: {workbookName: name}});
    for (const command of commands) expect((await runtime.execute(command)).status).not.toBe("rejected");
    bytes = (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes;
  } finally {runtime.dispose();}
  const previous = await currentWorkbookId(view);
  await view.evaluate(`(() => {const data = new DataTransfer(); data.items.add(new File([new Uint8Array(${JSON.stringify([...bytes])})], 'Grid.msheet'));
    const input = document.querySelector('[data-testid="workbook-open-file"]'); input.files = data.files; input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await settleOpenedWorkbook(view, previous, {reopen});
  await ui.wait(`document.querySelector('[data-testid="workbook-name"]')?.textContent`, name);
  await ui.saved();
  await view.evaluate(`new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))`);
  return ui;
}
const border = (row: number, col: number, side: "left" | "right" | "top" | "bottom", width = 4): WorkbookCommand => ({kind: "cells.borders", sheetId,
  writes: [{row, col, side, style: {color: "#111827", width, lineStyle: "solid"}}]});
const freeze = (rows: number, cols: number): WorkbookCommand => ({kind: "sheet.setFreeze", sheetId, rows, cols});
async function freezeFromToolbar(view: Bun.WebView, ui: Awaited<ReturnType<typeof fixture>>) {
  await ui.goTo("B3");
  await runMenuCommand(view, "view-freeze-panes");
  await ui.saved();
  expect((await ui.document()).sheets[sheetId]).toMatchObject({frozenRows: 2, frozenColumns: 1});
  await ui.goTo("A1");
}
async function clickButtonByLabel(view: Bun.WebView, label: string) {
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent.trim() === ${JSON.stringify(label)}).click()`);
}
export async function evaluateString(view: Bun.WebView, expression: string): Promise<string> {
  const result = await view.evaluate(expression);
  return String(result ?? "");
}

export async function waitForExpression(
  view: Bun.WebView,
  expression: string,
  expected: string,
  timeoutMs: number = 5_000,
): Promise<void> {
  const deadline = Date.now() + timeoutMs;
  let actual = "";

  while (Date.now() < deadline) {
    actual = await evaluateString(view, expression);
    if (actual === expected) return;
    await Bun.sleep(50);
  }

  expect(actual).toBe(expected);
}

export async function waitForActiveCellLabel(
  view: Bun.WebView,
  expected: string,
  timeoutMs: number = 5_000,
): Promise<void> {
  await waitForExpression(
    view,
    `(() => {
      const input = document.querySelector('[data-testid="active-cell-label"]');
      return input instanceof HTMLInputElement ? input.value : '';
    })()`,
    expected,
    timeoutMs,
  );
}

export async function waitForGridLayoutReady(
  view: Bun.WebView,
  timeoutMs: number = 5_000,
): Promise<void> {
  await waitForExpression(
    view,
    `(() => {
      const root = document.querySelector('[data-testid="workbook-grid"]');
      const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
      if (!(root instanceof HTMLElement) || !(canvas instanceof HTMLCanvasElement)) {
        return "false";
      }

      const rootRect = root.getBoundingClientRect();
      const canvasRect = canvas.getBoundingClientRect();
      return String(
        root.clientHeight > 0
        && root.clientHeight <= window.innerHeight + 1
        && Math.abs(canvasRect.top - rootRect.top) <= 1
        && Math.abs(canvasRect.left - rootRect.left) <= 1
      );
    })()`,
    "true",
    timeoutMs,
  );
}

export async function scrollGridViewport(
  view: Bun.WebView,
  {
    scrollLeft = 0,
    scrollTop = 0,
  }: GridViewportScrollTarget,
): Promise<void> {
  await waitForGridLayoutReady(view);
  await view.evaluate(`(async () => {
      const grid = document.querySelector('[data-testid="workbook-grid"]');
      if (!(grid instanceof HTMLElement)) {
        throw new Error("Missing grid root");
      }

      const waitForPaint = () => new Promise((resolve) => {
        requestAnimationFrame(() => requestAnimationFrame(resolve));
      });
      const dispatchWheel = (deltaX, deltaY) => {
        grid.dispatchEvent(new WheelEvent("wheel", {
          bubbles: true,
          cancelable: true,
          deltaMode: 0,
          deltaX,
          deltaY,
        }));
      };

      dispatchWheel(-1_000_000, -1_000_000);
      await waitForPaint();
      dispatchWheel(${scrollLeft}, ${scrollTop});
      await waitForPaint();
    })()`);
}

export async function clickCellThroughHitTarget(
  view: Bun.WebView,
  row: number,
  col: number,
  {
    scrollLeft = 0,
    scrollTop = 0,
  }: GridViewportScrollTarget = {},
): Promise<void> {
  await waitForGridLayoutReady(view);
  await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="grid-viewport-canvas"]');
      if (!(grid instanceof HTMLCanvasElement)) {
        throw new Error("Missing grid canvas");
      }

      const rect = grid.getBoundingClientRect();
      const clientX = Math.round(rect.left + ${ROW_HEADER_WIDTH} + ${(col * DEFAULT_COL_WIDTH) + (DEFAULT_COL_WIDTH / 2)} - ${scrollLeft});
      const clientY = Math.round(rect.top + ${COL_HEADER_HEIGHT} + ${(row * DEFAULT_ROW_HEIGHT) + (DEFAULT_ROW_HEIGHT / 2)} - ${scrollTop});
      const target = document.elementFromPoint(clientX, clientY);
      if (!(target instanceof Element)) {
        throw new Error(\`Missing hit target at \${clientX},\${clientY}\`);
      }

      const pointerInit = {
        bubbles: true,
        cancelable: true,
        clientX,
        clientY,
        button: 0,
        buttons: 1,
        pointerId: 1,
        pointerType: "mouse",
        isPrimary: true,
      };

      target.dispatchEvent(new PointerEvent("pointerdown", pointerInit));
      target.dispatchEvent(new PointerEvent("pointerup", {
        ...pointerInit,
        buttons: 0,
      }));
    })()`);
}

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
    const surfaceRect = surface.getBoundingClientRect();
    const frozenColumns = 1, frozenRows = 2;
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
    surface.dispatchEvent(new PointerEvent('pointerup', { ...init, buttons: 0 }));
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
    let wasLine = false, run = 0, maximumRun = 0;

    for (let y = startY; y < endY; y += 1) {
      const index = ((y * canvas.width) + x) * 4;
      const isLine = (
        data[index + 3] !== 0
        && data[index] < 245
        && data[index + 1] < 245
        && data[index + 2] < 245
      );
      if (isLine && !wasLine) lineCount += 1;
      run = isLine ? run + 1 : 0; maximumRun = Math.max(maximumRun, run);
      wasLine = isLine;
    }

    return String(lineCount >= ${minimumLineCount} && maximumRun <= Math.ceil(scaleY));
  })()`;
}

async function gridScenario0(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, []);
  const before = await ui.document();
    await view.evaluate(`document.querySelector('[data-testid="workbook-conditional-format-open"]').click()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[role="complementary"][aria-label="Conditional formatting"]'))`,
      "true",
    );
    const scrollLeft = 8 * DEFAULT_COL_WIDTH;
    await scrollGridViewport(view, { scrollLeft });

    await clickCellThroughHitTarget(view, 0, 13, { scrollLeft });
    await waitForActiveCellLabel(view, "N1");
  expect(await ui.document()).toEqual(before);
}

async function gridScenario1(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [border(4, 2, "right")]);
  const before = await ui.document();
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
        const grid = document.querySelector('[data-testid="workbook-grid"]');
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
  expect(await ui.document()).toEqual(before);
}

async function gridScenario2(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [border(4, 2, "right")]);
  const before = await ui.document();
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
        const grid = document.querySelector('[data-testid="workbook-grid"]');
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
  expect(await ui.document()).toEqual(before);
}

async function gridScenario3(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, []);
  const before = await ui.document();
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
  expect(await ui.document()).toEqual(before);
}

async function gridScenario4(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, []);
  const before = await ui.document();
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
  expect(await ui.document()).toEqual(before);
}

async function gridScenario5(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [border(6, 4, "bottom"), border(5, 4, "right"), freeze(3, 2)]);
  const before = await ui.document();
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
  expect(await ui.document()).toEqual(before);
}

async function gridScenario6(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, []);
  await freezeFromToolbar(view, ui);
  const before = await ui.document();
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
    await waitForActiveCellLabel(view, "A1");

    const scrollLeft = 4 * DEFAULT_COL_WIDTH;
    const scrollTop = 5 * DEFAULT_ROW_HEIGHT;
    await scrollGridViewport(view, { scrollLeft, scrollTop });

    await clickCellThroughGridPointerHandler(view, 7, 5, 1, { scrollLeft, scrollTop });
    await waitForActiveCellLabel(view, "F8");

    await clickCellThroughGridPointerHandler(view, 0, 0, 1, { scrollLeft, scrollTop });
    await waitForActiveCellLabel(view, "A1");
  expect(await ui.document()).toEqual(before);
}


function freezeDividersPaintedExpression(): string {
  return `(() => {
    const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
    const rect = canvas.getBoundingClientRect(), context = canvas.getContext('2d', {willReadFrequently: true});
    if (!context || !canvas.width || !rect.width) return false;
    const sx = canvas.width / rect.width, sy = canvas.height / rect.height;
    const pixels = context.getImageData(0, 0, canvas.width, canvas.height).data;
    // The translucent slate divider over the white sheet is approximately RGB(180,191,205).
    // Sample away from headers and selection; ordinary neutral gridlines must not qualify.
    const painted = (cssX, cssY) => {
      for (let y = Math.floor(cssY * sy); y < Math.ceil((cssY + 1) * sy); y++) {
        for (let x = Math.floor(cssX * sx); x < Math.ceil((cssX + 1) * sx); x++) {
          const i = (y * canvas.width + x) * 4;
          if (Math.abs(pixels[i] - 180) <= 3 && Math.abs(pixels[i + 1] - 191) <= 3 && Math.abs(pixels[i + 2] - 205) <= 3) return true;
        }
      }
      return false;
    };
    let vertical = 0, horizontal = 0;
    for (const fraction of [0.27, 0.39, 0.53, 0.67, 0.81]) {
      if (painted(${ROW_HEADER_WIDTH + DEFAULT_COL_WIDTH - 1}, rect.height * fraction)) vertical++;
      if (painted(rect.width * fraction, ${COL_HEADER_HEIGHT + 2 * DEFAULT_ROW_HEIGHT - 1})) horizontal++;
    }
    return vertical >= 4 && horizontal >= 4;
  })()`;
}

async function gridScenario7(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, []);
  expect(await view.evaluate(freezeDividersPaintedExpression())).toBe(false);
  await freezeFromToolbar(view, ui);
  const before = await ui.document();
  await waitForExpression(view, freezeDividersPaintedExpression(), "true");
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
        const grid = document.querySelector('[data-testid="workbook-grid"]');
        const viewportCanvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        if (
          !(grid instanceof HTMLElement)
          || !(viewportCanvas instanceof HTMLCanvasElement)
        ) {
          return 'missing';
        }
        const gridRect = grid.getBoundingClientRect();
        const canvasRect = viewportCanvas.getBoundingClientRect();
        return JSON.stringify({
          columnPinned: Math.abs(canvasRect.left - gridRect.left) <= 1,
          rowPinned: Math.abs(canvasRect.top - gridRect.top) <= 1,
          noSelectionHitRegion: !document.querySelector('[data-testid="selection-hit-region"]'),

        });
      })()`,
      JSON.stringify({
        columnPinned: true,
        rowPinned: true,
        noSelectionHitRegion: true,
      }),
    );
  await waitForExpression(view, freezeDividersPaintedExpression(), "true");
  expect(await ui.document()).toEqual(before);
}

async function gridScenario8(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, [border(0, 0, "bottom"), border(1, 0, "right"), freeze(2, 2)]);
  const before = await ui.document();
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
  expect(await ui.document()).toEqual(before);
}

async function gridScenario9(view: Bun.WebView, origin: string) {
  const hidden: WorkbookCommand = {kind: "sheet.setAxisRangeVisibility", sheetId, axis: "column", ranges: [{start: 2, end: 2}], hidden: true};
  let ui = await fixture(view, origin, [border(1, 2, "right", 1), hidden]);
  await waitForGridLayoutReady(view);
  await waitForExpression(view, borderCanvasHasPaintExpression("#111827"), "false");
  ui = await fixture(view, origin, [border(1, 3, "left", 1), hidden], "Keep both");
  const before = await ui.document();
  await waitForGridLayoutReady(view);
  await waitForExpression(view, borderCanvasHasPaintExpression("#111827"), "true");
  expect(await ui.document()).toEqual(before);
}

async function gridScenario10(view: Bun.WebView, origin: string) {
  const ui = await fixture(view, origin, []);
  const before = await ui.document();
    await view.evaluate(`(async () => {
      const grid = document.querySelector('[data-testid="workbook-grid"]');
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
  expect(await ui.document()).toEqual(before);
}

export const gridScenarios = [
  ['selects horizontally scrolled cells while the conditional format panel is open', 1287, 945, gridScenario0],
  ['keeps horizontally scrolled body borders behind sticky row headers', 1287, 945, gridScenario1],
  ['keeps scrolled body borders behind the sticky corner header', 1287, 945, gridScenario2],
  ['clips the first-column selection edge while scrolling back into view', 1287, 945, gridScenario3],
  ['keeps the column header bottom stroke unclipped after horizontal scroll', 1287, 945, gridScenario4],
  ['clips scrolled body borders at frozen pane boundaries', 1287, 945, gridScenario5],
  ['keeps frozen panes interactive after scrolling in a real browser', 1287, 945, gridScenario6],
  ['keeps frozen panes visually pinned during virtual scrolling', 1287, 945, gridScenario7],
  ['keeps frozen border overlays visually pinned during virtual scrolling', 1287, 945, gridScenario8],
  ['resolves collapsed hidden-column borders from the visible owner in a real browser', 1440, 900, gridScenario9],
  ['keeps empty-grid row borders crisp after repeated fractional scrolling', 1104, 761, gridScenario10],
] as const;
