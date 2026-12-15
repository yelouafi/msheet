import {test} from "bun:test";
import {failNextLibraryOperation, runFinderCommand, runSaveAs} from "./workbook-test-controls";
import {resolve} from "node:path";
import {origin, waitForExpression, captureFailure, ROOT_DIR} from "./harness";
test("replacement Save a copy produces a readable native workbook download", async () => {
  await using view = new Bun.WebView({width: 800, height: 600, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', '42');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
      const create = URL.createObjectURL;
      URL.createObjectURL = blob => {window.__downloadBlob = blob; return create(blob);};
      HTMLAnchorElement.prototype.click = function() {window.__downloadName = this.download;};
    })()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '42'`, "true");
    await runSaveAs(view, "msheet");
    await waitForExpression(view, `window.__downloadName === 'Untitled spreadsheet.msheet' && !!window.__downloadBlob`, "true");
    await view.evaluate(`(async () => {
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const {loadWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const imported = await new RuntimeMsheetFormatAdapter({}).import(new Uint8Array(await window.__downloadBlob.arrayBuffer()));
      const loaded = loadWorkbookSession(imported.document, {}, () => {});
      window.__downloadValue = loaded.status === 'loaded' ? loaded.session.snapshot().workbook.cell('sheet-1', {row: 0, col: 0})?.input : loaded.message;
      if (loaded.status === 'loaded') loaded.session.dispose();
    })()`);
    await waitForExpression(view, `window.__downloadValue === '42'`, "true");
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', '99');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
    })()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '99'`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await failNextLibraryOperation(view, "create");
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([window.__downloadBlob], 'Restored.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    // Import must durably create the library entry before replacing the open
    // workbook. A failed create preserves the edited workbook and can be retried.
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '99' && !!document.querySelector('[role="alert"]')`, "true");
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([window.__downloadBlob], 'Restored.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '42' && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const data = new DataTransfer(); data.setData('text/plain', '43'); grid.dispatchEvent(new ClipboardEvent('paste', {clipboardData: data, bubbles: true, cancelable: true}));})()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '43' && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await failNextLibraryOperation(view, "save");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const data = new DataTransfer(); data.setData('text/plain', '42'); grid.dispatchEvent(new ClipboardEvent('paste', {clipboardData: data, bubbles: true, cancelable: true}));})()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '42' && Array.from(document.querySelectorAll('button')).some(button => button.textContent === 'Retry save')`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Retry save').click()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '42' && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`window.__beforeReload = true`);
    await view.reload();
    await waitForExpression(view, `!window.__beforeReload && document.querySelector('textarea[aria-label="Formula bar"]')?.value === '42'`, "true");
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File(['broken'], 'Invalid.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `!!document.querySelector('[role="alert"]') && document.querySelector('textarea[aria-label="Formula bar"]')?.value === '42'`, "true");
    await view.evaluate(`(async () => {
      const {createWorkbookRuntime} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/workbook-runtime/src/index.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const runtime = createWorkbookRuntime({rows: 20, cols: 10}, error => {throw error;});
      let bytes;
      try {
        for (const command of [
          {kind: 'sheet.create', name: 'Report'},
          {kind: 'cells.write', sheetId: 'sheet-1', writes: [['Region', 'Amount'], ['North', '1250'], ['South', '=B2*2']]
            .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))},
          {kind: 'sheet.setDimensions', sheetId: 'sheet-1', axis: 'column', writes: [{index: 0, size: 160}]},
        ]) {
          const result = await runtime.execute(command);
          if (result.status !== 'committed') throw new Error(JSON.stringify(result));
        }
        window.__currentSheetCount = runtime.snapshot().document().sheetOrder.length;
        bytes = (await new RuntimeMsheetFormatAdapter({}).export(runtime.snapshot().document())).bytes;
      } finally {runtime.dispose();}
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Current.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Region' && document.querySelectorAll('[data-testid="workbook-sheet-tabs"] [role="tab"]').length === window.__currentSheetCount && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`(() => {
      const create = URL.createObjectURL;
      URL.createObjectURL = blob => {window.__xlsxBlob = blob; return create(blob);};
      HTMLAnchorElement.prototype.click = function() {window.__xlsxName = this.download;};
    })()`);
    await runFinderCommand(view, "file-download-xlsx");
    await waitForExpression(view, `window.__xlsxName === 'Current.xlsx' && !!window.__xlsxBlob && document.querySelector('[data-testid="workbook-file-warnings"]')?.textContent.includes('Downloaded Current.xlsx')`, "true");
    await view.evaluate(`(() => {
      const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', 'Changed');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));
    })()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Changed' && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`(() => {
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([window.__xlsxBlob], 'Restored.XLSX')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'Region' && document.querySelector('[data-testid="workbook-file-warnings"]')?.textContent.includes('You are editing a copy saved in this browser') && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
  } catch (error) {
    console.error(await view.evaluate(`({input: document.querySelector('textarea[aria-label="Formula bar"]')?.value,
      status: document.querySelector('[role="status"]')?.textContent, alerts: Array.from(document.querySelectorAll('[role="alert"]')).map(node => node.textContent),
      warnings: document.querySelector('[data-testid="workbook-file-warnings"]')?.textContent})`));
    await captureFailure(view, "workbook-native-download"); throw error;
  }
}, 30_000);
