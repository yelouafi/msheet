import { test } from "bun:test";
import {
  captureFailure,
  ensureWebviewTmpDir,
  navigateEnglishSpreadsheet,
  setCellInputFromStore,
  setSelection,
  waitForExpression,
  waitForGridLayoutReady,
} from "./harness";

async function setTextAreaValue(
  view: Bun.WebView,
  selector: string,
  value: string,
): Promise<void> {
  await view.evaluate(`(() => {
    const input = document.querySelector(${JSON.stringify(selector)});
    if (!(input instanceof HTMLTextAreaElement)) {
      throw new Error('Missing textarea: ' + ${JSON.stringify(selector)});
    }
    const descriptor = Object.getOwnPropertyDescriptor(
      HTMLTextAreaElement.prototype,
      'value',
    );
    descriptor?.set?.call(input, ${JSON.stringify(value)});
    input.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
}

async function setSelectValue(
  view: Bun.WebView,
  selector: string,
  value: string,
): Promise<void> {
  await view.evaluate(`(() => {
    const input = document.querySelector(${JSON.stringify(selector)});
    if (!(input instanceof HTMLSelectElement)) {
      throw new Error('Missing select: ' + ${JSON.stringify(selector)});
    }
    input.value = ${JSON.stringify(value)};
    input.dispatchEvent(new Event('change', { bubbles: true }));
  })()`);
}

async function saveNativeCopy(view: Bun.WebView, expectedCount: number): Promise<void> {
  await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {
    key: 's',
    ctrlKey: true,
    shiftKey: true,
    bubbles: true,
    cancelable: true,
  }))`);
  await waitForExpression(
    view,
    `String(globalThis.__releaseDownloads?.length ?? 0)`,
    String(expectedCount),
  );
}

async function createNewWorkbook(view: Bun.WebView): Promise<void> {
  await view.evaluate(`document.dispatchEvent(new KeyboardEvent('keydown', {
    key: 'n',
    ctrlKey: true,
    bubbles: true,
    cancelable: true,
  }))`);
  await waitForExpression(
    view,
    `(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { engine } = runtime.getSpreadsheetRuntime();
      const sheetId = engine.getState().sheetOrder[0];
      return engine.getCellData(sheetId, 0, 0)?.input ?? '';
    })()`,
    "",
  );
}

async function openNativeDownload(
  view: Bun.WebView,
  downloadIndex: number,
  fileName: string,
): Promise<void> {
  await view.evaluate(`(async () => {
    const input = document.querySelector('[data-testid="native-workbook-file-input"]');
    const entry = globalThis.__releaseDownloads?.[${downloadIndex}];
    if (!(input instanceof HTMLInputElement) || !entry) {
      throw new Error('Missing native workbook input or captured download');
    }
    const file = new File([await entry.blob.text()], ${JSON.stringify(fileName)}, {
      type: 'application/vnd.msheet+json',
    });
    Object.defineProperty(input, 'files', { configurable: true, value: [file] });
    input.dispatchEvent(new Event('change', { bubbles: true }));
  })()`);
  await waitForExpression(
    view,
    `(async () => {
      const runtime = await import('/src/store/spreadsheet-runtime.ts');
      const { engine } = runtime.getSpreadsheetRuntime();
      const sheetId = engine.getState().sheetOrder[0];
      return engine.getCellData(sheetId, 0, 0)?.input ?? '';
    })()`,
    "Region",
  );
}

test("gates the everyday create, open, edit, validate, print, save, and reopen lifecycle", async () => {
  await ensureWebviewTmpDir();

  await using view = new Bun.WebView({
    width: 1440,
    height: 900,
    dataStore: "ephemeral",
  });

  try {
    await navigateEnglishSpreadsheet(view);
    await waitForGridLayoutReady(view);
    await view.evaluate(`(() => {
      globalThis.__releaseDownloads = [];
      URL.createObjectURL = (blob) => {
        const index = globalThis.__releaseDownloads.length;
        globalThis.__releaseDownloads.push({
          blob,
          download: '',
          href: 'blob:release-' + index,
        });
        return 'blob:release-' + index;
      };
      URL.revokeObjectURL = () => {};
      HTMLAnchorElement.prototype.click = function () {
        const entry = globalThis.__releaseDownloads.at(-1);
        if (entry) {
          entry.download = this.download;
          entry.href = this.href;
        }
      };
    })()`);

    // Create a portable starting point, then prove the browser open path before
    // exercising the rest of the everyday workflow.
    await setCellInputFromStore(view, 0, 0, "Region");
    await setCellInputFromStore(view, 0, 1, "Amount");
    await saveNativeCopy(view, 1);
    await createNewWorkbook(view);
    await openNativeDownload(view, 0, "Lifecycle.msheet");

    // Edit through the durable/session path and author validation through the
    // actual browser dialog and dropdown.
    await setSelection(view, 1, 0, 1, 0);
    await view.click('[role="menuitem"][aria-controls="app-menu-data"]');
    await waitForExpression(
      view,
      `String(document.querySelector('[data-menu-category="data"] [data-command-id="data-validation"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await view.click('[data-menu-category="data"] [data-command-id="data-validation"]');
    await waitForExpression(
      view,
      `document.querySelector('[role="dialog"]')?.getAttribute('aria-label') ?? ''`,
      "Data validation",
    );
    await setTextAreaValue(
      view,
      '[data-testid="data-validation-values-input"]',
      "North\nSouth",
    );
    await setSelectValue(
      view,
      '[data-testid="data-validation-invalid-behavior"]',
      "reject",
    );
    await view.evaluate(`(() => {
      const dialog = document.querySelector('[role="dialog"][aria-label="Data validation"]');
      const button = dialog
        ? Array.from(dialog.querySelectorAll('button'))
          .find((candidate) => candidate.textContent?.trim() === 'Apply')
        : null;
      if (!(button instanceof HTMLButtonElement)) {
        throw new Error('Missing data validation Apply button');
      }
      button.click();
    })()`);
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="data-validation-dropdown-button"]') instanceof HTMLButtonElement)`,
      "true",
    );
    await view.click('[data-testid="data-validation-dropdown-button"]');
    await view.click('[data-testid="data-validation-option-1"]');
    await setCellInputFromStore(view, 1, 1, "1250");
    await setCellInputFromStore(view, 2, 0, "North");
    await setCellInputFromStore(view, 2, 1, "=B2*2");

    // Exercise the renderer-owned preview and the browser print effect, then
    // persist the changed page settings in the second portable copy.
    await view.evaluate(`(() => {
      window.print = () => {
        document.documentElement.dataset.releasePrintInvoked = 'true';
      };
      document.dispatchEvent(new KeyboardEvent('keydown', {
        key: 'p',
        ctrlKey: true,
        bubbles: true,
        cancelable: true,
      }));
    })()`);
    await waitForExpression(
      view,
      `String(!!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );
    await waitForExpression(
      view,
      `String(document.querySelector('[data-testid="print-preview"]')?.textContent?.includes('South') ?? false)`,
      "true",
    );
    await setSelectValue(view, '[data-testid="print-orientation"]', "landscape");
    await view.click('[data-testid="print-browser-button"]');
    await waitForExpression(
      view,
      `document.documentElement.dataset.releasePrintInvoked ?? ''`,
      "true",
    );
    await view.click('button[aria-label="Close print preview"]');
    await waitForExpression(
      view,
      `String(!document.querySelector('[data-testid="print-preview"]'))`,
      "true",
    );

    await saveNativeCopy(view, 2);
    await waitForExpression(
      view,
      `(async () => {
        const entry = globalThis.__releaseDownloads?.[1];
        if (!entry) return '';
        const envelope = JSON.parse(await entry.blob.text());
        const sheetId = envelope.document.sheetOrder[0];
        const sheet = envelope.document.sheets[sheetId];
        return JSON.stringify({
          download: entry.download,
          orientation: sheet.printSettings?.orientation ?? '',
          validationValues: sheet.dataValidationRules?.[0]?.condition?.values ?? [],
        });
      })()`,
      JSON.stringify({
        download: "Lifecycle.msheet",
        orientation: "landscape",
        validationValues: ["North", "South"],
      }),
    );

    await createNewWorkbook(view);
    await openNativeDownload(view, 1, "Lifecycle-roundtrip.msheet");
    await waitForExpression(
      view,
      `(async () => {
        const runtime = await import('/src/store/spreadsheet-runtime.ts');
        const { engine } = runtime.getSpreadsheetRuntime();
        const sheetId = engine.getState().sheetOrder[0];
        const validation = engine.getDataValidationRule(sheetId, { row: 1, col: 0 });
        const print = engine.getWorksheetPrintSettings(sheetId);
        return JSON.stringify({
          amount: engine.getCellData(sheetId, 1, 1)?.input ?? '',
          formula: engine.getCellData(sheetId, 2, 1)?.input ?? '',
          orientation: print.orientation,
          region: engine.getCellData(sheetId, 1, 0)?.input ?? '',
          validation: validation?.condition.kind === 'list'
            ? validation.condition.values
            : [],
        });
      })()`,
      JSON.stringify({
        amount: "1250",
        formula: "=B2*2",
        orientation: "landscape",
        region: "South",
        validation: ["North", "South"],
      }),
    );
  } catch (error) {
    const screenshotPath = await captureFailure(view, "release-lifecycle-failure");
    throw new Error(
      `Release lifecycle WebView test failed. Screenshot: ${screenshotPath}\n${
        error instanceof Error ? error.message : String(error)
      }`,
    );
  }
}, 35_000);
