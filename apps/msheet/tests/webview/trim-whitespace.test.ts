import { test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  waitForExpression,
} from "./harness";

test("trims selected literal text from the shared toolbar command in a real browser", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 2_100,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await view.evaluate(`(async () => {
      const { setCellInput, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      setCellInput(0, 0, '  Tea   house  ');
      setCellInput(0, 1, '=\"  formula   text  \"');
      setCellInput(0, 2, '42');
      setCellInput(1, 0, '  Mint  ');
      setCellInput(1, 3, '  outside  ');
      setSelection({ row: 0, col: 0 }, { row: 1, col: 2 });
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const toolbar = document.querySelector('[data-testid="toolbar-main"]');
        const button = document.querySelector(
          '[data-testid="toolbar-main"] [data-command-id="trim-whitespace"]',
        );
        return button instanceof HTMLButtonElement
          ? String(toolbar?.getAttribute('data-layout-mode') === 'full' && !button.disabled)
          : '';
      })()`,
      "true",
    );
    await view.evaluate(`(() => {
      const button = document.querySelector(
        '[data-testid="toolbar-main"] [data-command-id="trim-whitespace"]',
      );
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing Trim whitespace toolbar button');
      }
      button.click();
    })()`);

    await waitForExpression(
      view,
      `(async () => {
        const { getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
        const state = getSpreadsheetStoreDebugSnapshot();
        const formula = getCellData(state.activeSheetId, 0, 1);
        return JSON.stringify({
          text: getCellData(state.activeSheetId, 0, 0)?.input ?? null,
          formula: formula ? {
            input: formula.input,
            source: formula.source?.kind ?? null,
            value: formula.value,
          } : null,
          numberSource: getCellData(state.activeSheetId, 0, 2)?.source?.kind ?? null,
          secondText: getCellData(state.activeSheetId, 1, 0)?.input ?? null,
          outside: getCellData(state.activeSheetId, 1, 3)?.input ?? null,
          selection: state.selection.ranges,
          focused: document.activeElement?.getAttribute('data-testid') ?? null,
        });
      })()`,
      JSON.stringify({
        text: "Tea house",
        formula: {
          input: '=\"  formula   text  \"',
          source: "formula",
          value: "  formula   text  ",
        },
        numberSource: "number",
        secondText: "Mint",
        outside: "  outside  ",
        selection: [{
          start: { row: 0, col: 0 },
          end: { row: 1, col: 2 },
        }],
        focused: "grid-root",
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "webview-trim-whitespace-failure");
    throw new Error(
      `Bun WebView Trim Whitespace test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);

test("trims selected text from the compact toolbar and restores grid focus", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 768,
    height: 800,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await view.evaluate(`(async () => {
      const { setCellInput, setSelection } = await import('/src/test-utils/spreadsheet-test-commands.ts');
      setCellInput(0, 0, '  Compact   toolbar  ');
      setSelection({ row: 0, col: 0 }, { row: 0, col: 0 });
    })()`);

    await waitForExpression(
      view,
      `(() => {
        const toolbar = document.querySelector('[data-testid="toolbar-main"]');
        const content = document.querySelector('[data-testid="toolbar-content"]');
        const moreTools = document.querySelector(
          '[data-testid="toolbar-main"] button[title="More tools"]',
        );
        const commandSearch = document.querySelector(
          '[data-testid="toolbar-main"] button[aria-label^="Search commands"]',
        );
        const directCommand = document.querySelector(
          '[data-testid="toolbar-main"] > * > [data-command-id="trim-whitespace"]',
        );
        const moreRect = moreTools?.getBoundingClientRect();
        const searchRect = commandSearch?.getBoundingClientRect();
        return String(
          toolbar?.getAttribute('data-layout-mode') === 'condensed'
          && content instanceof HTMLElement
          && content.scrollWidth <= content.clientWidth + 1
          && moreRect
          && moreRect.right <= window.innerWidth
          && searchRect
          && searchRect.right <= window.innerWidth
          && directCommand === null
        );
      })()`,
      "true",
    );
    await view.evaluate(`(() => {
      const moreTools = document.querySelector(
        '[data-testid="toolbar-main"] button[title="More tools"]',
      );
      if (!(moreTools instanceof HTMLButtonElement)) {
        throw new Error('Missing compact More tools button');
      }
      moreTools.click();
    })()`);
    await waitForExpression(
      view,
      `(() => {
        const command = document.querySelector(
          '[data-testid="toolbar-more-tools-menu"] [data-command-id="trim-whitespace"]',
        );
        return command instanceof HTMLButtonElement ? String(!command.disabled) : '';
      })()`,
      "true",
    );
    await view.evaluate(`(() => {
      const command = document.querySelector(
        '[data-testid="toolbar-more-tools-menu"] [data-command-id="trim-whitespace"]',
      );
      if (!(command instanceof HTMLButtonElement)) {
        throw new Error('Missing compact Trim whitespace command');
      }
      command.click();
    })()`);

    await waitForExpression(
      view,
      `(async () => {
        const { getCellData } = await import('/src/test-utils/spreadsheet-test-commands.ts');
        const { getSpreadsheetStoreDebugSnapshot } = await import('/tests/spreadsheet-store-debug.ts');
        const state = getSpreadsheetStoreDebugSnapshot();
        return JSON.stringify({
          text: getCellData(state.activeSheetId, 0, 0)?.input ?? null,
          menuOpen: !!document.querySelector('[data-testid="toolbar-more-tools-menu"]'),
          focused: document.activeElement?.getAttribute('data-testid') ?? null,
        });
      })()`,
      JSON.stringify({
        text: "Compact toolbar",
        menuOpen: false,
        focused: "grid-root",
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(
      view,
      "webview-trim-whitespace-compact-failure",
    );
    throw new Error(
      `Bun WebView compact Trim Whitespace test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 20_000);
