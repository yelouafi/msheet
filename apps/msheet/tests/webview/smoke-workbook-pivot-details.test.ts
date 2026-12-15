import {expect, test} from "bun:test";
import {resolve} from "node:path";
import {origin, waitForExpression, captureFailure, ensureWebviewTmpDir, ROOT_DIR} from "./harness";

test("Show details creates retained source rows with undo, redo and saved reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  const formula = `document.querySelector('textarea[aria-label="Formula bar"]')?.value`;
  const goTo = async (reference: string) => {
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-formula-bar"] input'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(reference)});
      input.dispatchEvent(new Event('input', {bubbles: true}));
      input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
  };
  const history = async (redo: boolean) => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'z', ctrlKey: true, shiftKey: ${redo}, bubbles: true, cancelable: true}));})()`);
  };
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await view.evaluate(`(async () => {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = 'sheet-1';
      await session.execute({kind: 'cells.write', sheetId, writes: [['Region', 'Sales'], ['North', '10'], ['South', '20']]
        .flatMap((row, r) => row.map((input, col) => ({row: r + 10, col, input})))});
      const outcome = await session.execute({kind: 'pivot.create', name: 'Report', sheetId, anchor: {row: 0, col: 0},
        source: {kind: 'range', sheetId, range: {start: {row: 10, col: 0}, end: {row: 12, col: 1}}, fieldIds: ['region', 'sales'], refreshPolicy: 'manual'},
        definition: {rowFieldIds: ['region'], columnFieldIds: [], filters: [], measures: [{id: 'sum', sourceFieldId: 'sales', caption: 'Sales', summarizeBy: 'sum'}]}});
      if (outcome.status !== 'committed') throw new Error(JSON.stringify(outcome));
      await session.execute({kind: 'cells.write', sheetId, writes: [{row: 11, col: 1, input: '99'}]});
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Pivot.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-panel"]')`, "true");
    await goTo("B4"); await waitForExpression(view, `document.querySelector('[data-testid="workbook-formula-bar"] input')?.value`, "B4");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'ContextMenu', bubbles: true, cancelable: true}));})()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-context-pivot.showDetails"]')`, "true");
    expect(await view.evaluate(`document.querySelector('[data-testid="workbook-context-pivot.showDetails"]').textContent`)).toBe("Show details");
    await view.evaluate(`document.querySelector('[data-testid="workbook-context-pivot.showDetails"]').scrollIntoView({block:'nearest'})`);
    expect(await view.evaluate(`document.querySelector('[data-testid="workbook-context-pivot.showDetails"]').disabled`)).toBe(false);
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-details-menu.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.click('[data-testid="workbook-context-pivot.showDetails"]');
    await waitForExpression(view, formula, "Region");
    await goTo("B2"); await waitForExpression(view, formula, "10");
    await goTo("A3"); await waitForExpression(view, formula, "South");
    await history(false); await waitForExpression(view, `document.querySelector('[data-testid="workbook-formula-bar"] input')?.value`, "B4");
    await history(true); await waitForExpression(view, formula, "Region");
    await goTo("B3"); await waitForExpression(view, formula, "20");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-details-extract.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await waitForExpression(view, `Array.from(document.querySelectorAll('[role="tab"]')).some(tab => tab.textContent === 'Details 1')`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('[role="tab"]')).find(tab => tab.textContent === 'Details 1').click()`);
    await goTo("B2"); await waitForExpression(view, formula, "10");
  } catch (error) {await captureFailure(view, "workbook-pivot-details-failure"); throw error;}
}, 60_000);
