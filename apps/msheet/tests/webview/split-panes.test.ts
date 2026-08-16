import { expect, test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  origin,
  waitForActiveCellLabel,
  waitForExpression,
  waitForGridLayoutReady,
} from "./harness";

async function openViewMenu(view: Bun.WebView): Promise<void> {
  await view.click('[data-testid="app-menu-bar"] button[aria-controls="app-menu-view"]');
  await waitForExpression(
    view,
    `String(!!document.querySelector('[data-menu-category="view"]'))`,
    "true",
  );
  await view.click('[data-testid="app-menu-submenu-view-split"]');
  await waitForExpression(
    view,
    `String(!!document.querySelector('[data-testid="app-menu-submenu-view-split-menu"]'))`,
    "true",
  );
}

test("renders, scrolls, drags, and persists combined split panes", async () => {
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
      commands.setActiveCell({ row: 2, col: 2 });
    })()`);
    await waitForActiveCellLabel(view, "C3");

    await openViewMenu(view);
    await view.click('[data-command-id="split-horizontally"]');
    await openViewMenu(view);
    await view.click('[data-command-id="split-vertically"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="grid-page-view"]')?.getAttribute('data-split-pane-count') ?? ''`,
      "4",
    );
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="grid-horizontal-split-bar"]')
        && !!document.querySelector('[data-testid="grid-vertical-split-bar"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `(() => {
        const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
        const horizontal = document.querySelector('[data-testid="grid-horizontal-split-bar"]');
        const vertical = document.querySelector('[data-testid="grid-vertical-split-bar"]');
        if (!(canvas instanceof HTMLElement)
          || !(horizontal instanceof HTMLElement)
          || !(vertical instanceof HTMLElement)) return 'false';
        const canvasRect = canvas.getBoundingClientRect();
        const horizontalRect = horizontal.getBoundingClientRect();
        const verticalRect = vertical.getBoundingClientRect();
        return String(
          horizontalRect.left <= canvasRect.left + 1
          && horizontalRect.right >= canvasRect.right - 1
          && verticalRect.top <= canvasRect.top + 1
          && verticalRect.bottom >= canvasRect.bottom - 1
        );
      })()`,
      "true",
    );

    await view.evaluate(`(() => {
      const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
      if (!(canvas instanceof HTMLCanvasElement)) throw new Error('Missing grid canvas');
      const rect = canvas.getBoundingClientRect();
      canvas.dispatchEvent(new WheelEvent('wheel', {
        bubbles: true,
        cancelable: true,
        clientX: rect.right - 30,
        clientY: rect.bottom - 30,
        deltaY: 180,
      }));
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="grid-split-pane-overlay"]')?.getAttribute('data-active-split-pane') ?? ''`,
      "bottom-right",
    );
    const paneScrolls = JSON.parse(String(await view.evaluate(`(() => {
      return document.querySelector('[data-testid="grid-split-pane-overlay"]')
        ?.getAttribute('data-pane-scrolls') ?? '{}';
    })()`))) as Record<string, { scrollLeft: number; scrollTop: number }>;
    expect(paneScrolls["bottom-right"]?.scrollTop).toBeGreaterThan(0);
    expect(paneScrolls["bottom-left"]?.scrollTop).toBeGreaterThan(0);
    expect(paneScrolls["top-right"]?.scrollTop ?? 0).toBe(0);
    await waitForActiveCellLabel(view, "C3");

    await view.evaluate(`(() => {
      const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
      if (!(canvas instanceof HTMLCanvasElement)) throw new Error('Missing grid canvas');
      const rect = canvas.getBoundingClientRect();
      canvas.dispatchEvent(new WheelEvent('wheel', {
        bubbles: true,
        cancelable: true,
        clientX: rect.left + 100,
        clientY: rect.top + 100,
        deltaY: 1,
      }));
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="grid-split-pane-overlay"]')?.getAttribute('data-active-split-pane') ?? ''`,
      "top-left",
    );
    await waitForActiveCellLabel(view, "C3");

    const barLeftBefore = Number(await view.evaluate(`(() => {
      const bar = document.querySelector('[data-testid="grid-vertical-split-bar"]');
      return bar instanceof HTMLElement ? bar.getBoundingClientRect().left : 0;
    })()`));
    await view.evaluate(`(() => {
      const bar = document.querySelector('[data-testid="grid-vertical-split-bar"]');
      if (!(bar instanceof HTMLElement)) throw new Error('Missing vertical split bar');
      const rect = bar.getBoundingClientRect();
      const pointerId = 41;
      bar.dispatchEvent(new PointerEvent('pointerdown', {
        bubbles: true,
        cancelable: true,
        button: 0,
        buttons: 1,
        clientX: rect.left + rect.width / 2,
        clientY: rect.top + 20,
        isPrimary: true,
        pointerId,
        pointerType: 'mouse',
      }));
      bar.dispatchEvent(new PointerEvent('pointermove', {
        bubbles: true,
        cancelable: true,
        buttons: 1,
        clientX: rect.left + 140,
        clientY: rect.top + 20,
        isPrimary: true,
        pointerId,
        pointerType: 'mouse',
      }));
      bar.dispatchEvent(new PointerEvent('pointerup', {
        bubbles: true,
        cancelable: true,
        buttons: 0,
        clientX: rect.left + 140,
        clientY: rect.top + 20,
        isPrimary: true,
        pointerId,
        pointerType: 'mouse',
      }));
    })()`);
    await waitForExpression(
      view,
      `String(Math.abs((document.querySelector('[data-testid="grid-vertical-split-bar"]')
        ?.getBoundingClientRect().left ?? 0) - ${barLeftBefore}) > 50)`,
      "true",
    );
    const scrollsAfterDrag = JSON.parse(String(await view.evaluate(`(() => {
      return document.querySelector('[data-testid="grid-split-pane-overlay"]')
        ?.getAttribute('data-pane-scrolls') ?? '{}';
    })()`))) as Record<string, { scrollLeft: number; scrollTop: number }>;
    expect(scrollsAfterDrag["bottom-right"]?.scrollTop).toBeGreaterThan(0);

    await view.evaluate(`(() => {
      const canvas = document.querySelector('[data-testid="grid-viewport-canvas"]');
      if (!(canvas instanceof HTMLCanvasElement)) throw new Error('Missing grid canvas');
      const rect = canvas.getBoundingClientRect();
      canvas.dispatchEvent(new WheelEvent('wheel', {
        bubbles: true,
        cancelable: true,
        clientX: rect.right - 30,
        clientY: rect.bottom - 30,
        deltaY: 1,
      }));
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="grid-split-pane-overlay"]')?.getAttribute('data-active-split-pane') ?? ''`,
      "bottom-right",
    );
    const sheetOneScrolls = JSON.parse(String(await view.evaluate(`(() => {
      return document.querySelector('[data-testid="grid-split-pane-overlay"]')
        ?.getAttribute('data-pane-scrolls') ?? '{}';
    })()`))) as Record<string, { scrollLeft: number; scrollTop: number }>;
    const sheetOneRightScrollTop = sheetOneScrolls["bottom-right"]?.scrollTop ?? 0;

    await view.click('[data-testid="add-sheet-button"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="grid-page-view"]')?.getAttribute('data-split-pane-count') ?? ''`,
      "1",
    );
    await view.evaluate(`(() => {
      const firstTab = document.querySelectorAll('[data-testid="sheet-tab"]')[0];
      if (!(firstTab instanceof HTMLElement)) throw new Error('Missing first sheet tab');
      firstTab.click();
    })()`);
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="grid-split-pane-overlay"]')?.getAttribute('data-active-split-pane') ?? ''`,
      "bottom-right",
    );
    await waitForExpression(
      view,
      `(() => {
        const raw = document.querySelector('[data-testid="grid-split-pane-overlay"]')
          ?.getAttribute('data-pane-scrolls') ?? '{}';
        return String(JSON.parse(raw)['bottom-right']?.scrollTop ?? 0);
      })()`,
      String(sheetOneRightScrollTop),
    );

    await view.navigate(origin);
    await waitForExpression(view, "document.title", "msheet");
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="grid-page-view"]')?.getAttribute('data-split-pane-count') ?? ''`,
      "4",
    );
    await waitForActiveCellLabel(view, "A1");

    await view.click('[data-testid="app-menu-bar"] button[aria-controls="app-menu-file"]');
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-menu-category="file"]'))`,
      "true",
    );
    await view.click('[data-command-id="file-new-workbook"]');
    await waitForExpression(
      view,
      `document.querySelector('[data-testid="grid-page-view"]')?.getAttribute('data-split-pane-count') ?? ''`,
      "1",
    );
    await waitForExpression(
      view,
      `localStorage.getItem('msheet-split-pane-preferences') ?? ''`,
      "{}",
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-split-panes-failure");
    throw new Error(
      `Bun WebView split-pane test failed. Screenshot: ${screenshotPath}\n${error instanceof Error ? error.message : String(error)}`,
    );
  }
}, 20_000);
