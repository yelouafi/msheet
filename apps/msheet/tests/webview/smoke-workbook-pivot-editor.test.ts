import {addPivotField, clickWorkbookButton, openPanelSection, openPivotValueSettings, revealPivotItemEditor, runPivotItemMenu} from "./workbook-test-controls";
import {expect, test} from "bun:test";
import {openWorkbookBrowser} from "./workbook-browser";
import {resolve} from "node:path";
import {origin, waitForExpression, captureFailure, ensureWebviewTmpDir, trackWorkbookWorkers, ROOT_DIR, pressKey} from "./harness";
test("replacement PivotTable panel edits fields and persists its report", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await trackWorkbookWorkers(view);
    await view.evaluate(`(async () => {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = 'sheet-1';
      await session.execute({kind: 'cells.write', sheetId, writes: [['Month', 'Sales'], ['Jan', '10'], ['Feb', '20']]
        .flatMap((row, r) => row.map((input, col) => ({row: r + 10, col, input})))});
      const outcome = await session.execute({kind: 'pivot.create', name: 'Report', sheetId, anchor: {row: 0, col: 0},
        source: {kind: 'range', sheetId, range: {start: {row: 10, col: 0}, end: {row: 12, col: 1}}, fieldIds: ['month', 'sales'], refreshPolicy: 'manual'},
        definition: {rowFieldIds: ['month'], columnFieldIds: [], filters: [], measures: [{id: 'sales', sourceFieldId: 'sales', caption: 'Sales', summarizeBy: 'sum'}]}});
      if (outcome.status !== 'committed') throw new Error(JSON.stringify(outcome));
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Pivot.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-panel"]')`, "true");
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="workbook-pivot-name"]');
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'Revenue'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await view.evaluate(`document.querySelector('[data-testid="workbook-pivot-name"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-panel"] [data-testid="panel-target"]')?.textContent.startsWith('Revenue · ')`, "true");
    await addPivotField(view, "Sales", "values");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-area-values"]')?.textContent.includes('Sum of Sales')`, "true");
    await runPivotItemMenu(view, "month", "Move to Columns");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-area-columns"] [data-testid="workbook-pivot-item-month"]')`, "true");
    await openPanelSection(view, '[data-testid="workbook-pivot-axis-presentation-month"]');
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-axis-presentation-month"] select')`, "true");
    await view.evaluate(`(() => {const select = document.querySelector('[data-testid="workbook-pivot-axis-presentation-month"] select'); select.value = 'label:descending'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-axis-presentation-month"] select')?.value === 'label:descending'`, "true");
    await view.evaluate(`(() => {const select = document.querySelectorAll('[data-testid="workbook-pivot-axis-presentation-month"] select')[1]; select.value = 'automatic'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await waitForExpression(view, `document.querySelectorAll('[data-testid="workbook-pivot-axis-presentation-month"] select')[1]?.value === 'automatic'`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-pivot-axis-presentation-month"] input[type="checkbox"]').click()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-axis-presentation-month"] input[type="checkbox"]')?.checked === true`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-pivot-axis-presentation-month"]').scrollIntoView({block: 'center'})`);
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-sort-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`document.querySelector('[data-testid="workbook-pivot-presentation"] [data-panel-section-toggle]').scrollIntoView({block: 'center'})`);
    await view.click('[data-testid="workbook-pivot-presentation"] [data-panel-section-toggle]');
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-style"]')`, "true");
    await view.evaluate(`(() => {const select = document.querySelector('[data-testid="workbook-pivot-style"]'); select.value = 'mediumGreen'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-editor-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.evaluate(`(() => {const panel = document.querySelector('[data-testid="workbook-pivot-panel"] fieldset'); panel.scrollTop = panel.scrollHeight;})()`);
    await waitForExpression(view, `(() => {const panel = document.querySelector('[data-testid="workbook-pivot-panel"] fieldset'); const item = document.querySelector('[data-testid="workbook-pivot-area-values"] > div:last-child'); return item.getBoundingClientRect().bottom <= panel.getBoundingClientRect().bottom;})()`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-editor-values-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    // Value field settings: a popover from the chip whose controls apply live.
    const settings = await openPivotValueSettings(view, "sales");
    await view.evaluate(`(() => {const select = document.querySelector('${settings} select'); select.value = 'average'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await waitForExpression(view, `document.querySelector('${settings} select')?.value === 'average'`, "true");
    const setText = (selector: string, value: string) => view.evaluate(`(() => {const input = document.querySelector('${selector}');
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, ${JSON.stringify(value)}); input.dispatchEvent(new Event('input', {bubbles: true}));
      input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
    await waitForExpression(view, `!document.querySelector('[data-testid="workbook-pivot-panel"] fieldset').disabled`, "true");
    await setText(`${settings} input[type="text"]`, "Net sales");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-item-sales"] > div > span')?.textContent === 'Net sales'`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-pivot-measure-format-sales"]').click()`);
    await waitForExpression(view, `Array.from(document.querySelectorAll('[role="menu"] [role="menuitem"]')).some(item => item.textContent.includes('Custom format'))`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('[role="menu"] [role="menuitem"]')).find(item => item.textContent.includes('Custom format')).click()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-measure-custom-format-sales"]')`, "true");
    await setText('[data-testid="workbook-pivot-measure-custom-format-sales"]', "0.00");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-measure-format-sales"]')?.getAttribute('aria-label')?.includes('Custom')`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-calculation-sales"] select')`, "true");
    await view.evaluate(`(() => {const select = document.querySelector('[data-testid="workbook-pivot-calculation-sales"] select'); select.value = 'differenceFrom'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await waitForExpression(view, `document.querySelectorAll('[data-testid="workbook-pivot-calculation-sales"] select').length === 3`, "true");
    await view.evaluate(`(() => {const select = document.querySelectorAll('[data-testid="workbook-pivot-calculation-sales"] select')[2]; select.value = 'item-0'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await waitForExpression(view, `document.querySelectorAll('[data-testid="workbook-pivot-calculation-sales"] select')[2]?.value === 'item-0'`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`document.querySelector('[data-testid="workbook-pivot-measure-sales"]').scrollIntoView({block: 'center'})`);
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-measure-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-name"]')?.value === 'Revenue' && document.querySelector('[data-testid="workbook-pivot-area-values"]')?.textContent.includes('Sum of Sales')`, "true");
    await openPanelSection(view, '[data-testid="workbook-pivot-presentation"]');
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-style"]')?.value === 'mediumGreen'`, "true");
    await openPivotValueSettings(view, "sales");
    await waitForExpression(view, `document.querySelector('${settings} select')?.value === 'average' && document.querySelector('[data-testid="workbook-pivot-measure-custom-format-sales"]')?.value === '0.00'`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-calculation-sales"] select')?.value === 'differenceFrom' && document.querySelectorAll('[data-testid="workbook-pivot-calculation-sales"] select')[2]?.value === 'item-0'`, "true");
    await addPivotField(view, "Month", "filters");
    // Filters are edited in the grid menus; the field list links to them.
    const reportFilterLink = `[data-testid="workbook-pivot-area-filters"] button[aria-label="Filter Month in the grid"]`;
    await waitForExpression(view, `document.querySelectorAll('[data-testid="workbook-pivot-area-filters"] [data-pivot-drop-item]').length === 1`, "true");
    await waitForExpression(view, `!!document.querySelector('${reportFilterLink}')`, "true");
    await view.evaluate(`document.querySelector('${reportFilterLink}').click()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="pivot-table-filter-menu"] input[aria-label="Jan"]')`, "true");
    await view.evaluate(`document.querySelector('[data-testid="pivot-table-filter-menu"] input[aria-label="Jan"]').click()`);
    await view.evaluate(`document.querySelector('[data-testid="pivot-table-filter-apply"]').click()`);
    await waitForExpression(view, `!document.querySelector('[data-testid="pivot-table-filter-menu"]') && document.querySelector('[data-testid^="pivot-table-filter-anchor-"]')?.dataset.filterActive === 'true'`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-filter-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await waitForExpression(view, `document.querySelector('[data-testid^="pivot-table-filter-anchor-"]')?.dataset.filterActive === 'true'`, "true");
    // The grid menu selected its own cell, which reloads as the working position: select the report's A3 again for its panel.
    const reselectReport = async () => {
      const [x, y] = await view.evaluate(`(() => {const rect = document.querySelector('[data-testid="workbook-grid"]').getBoundingClientRect(); return [Math.round(rect.left + 100), Math.round(rect.top + 83)];})()`) as [number, number];
      await view.click(x, y);
      await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-panel"]')`, "true");
    };
    await reselectReport();
    const rowFilterLink = `[data-testid="workbook-pivot-area-columns"] button[aria-label="Filter Month in the grid"]`;
    await waitForExpression(view, `!!document.querySelector('${rowFilterLink}')`, "true");
    await view.evaluate(`document.querySelector('${rowFilterLink}').click()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="pivot-table-grid-label-filter"]')`, "true");
    await view.evaluate(`(() => {const select = document.querySelector('[data-testid="pivot-table-grid-label-filter"]'); select.value = 'equals'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="pivot-table-label-filter-value"]')`, "true");
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="pivot-table-label-filter-value"]');
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'Feb'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await view.evaluate(`document.querySelector('[data-testid="pivot-table-label-filter-apply"]').click()`);
    await waitForExpression(view, `!document.querySelector('[data-testid="pivot-table-label-filter-dialog"]') && !document.querySelector('[data-testid="pivot-table-grid-field-menu"]')`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-axis-filter-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await reselectReport();
    await waitForExpression(view, `!!document.querySelector('${rowFilterLink}')`, "true");
    await view.evaluate(`document.querySelector('${rowFilterLink}').click()`);
    await waitForExpression(view, `document.querySelector('[data-testid="pivot-table-grid-label-filter-summary"]')?.textContent.includes('Feb')`, "true");
    await view.evaluate(`document.querySelector('[data-testid="pivot-table-grid-filter-cancel"]').click()`);
    await waitForExpression(view, `!document.querySelector('[data-testid="pivot-table-grid-field-menu"]')`, "true");
    await openPanelSection(view, '[data-testid="workbook-pivot-axis-presentation-month"]');
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-axis-presentation-month"] select')?.value === 'label:descending' && document.querySelectorAll('[data-testid="workbook-pivot-axis-presentation-month"] select')[1]?.value === 'automatic'`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-axis-presentation-month"] input[type="checkbox"]')?.checked === true`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-pivot-panel"] button')).find(button => button.textContent === 'Delete PivotTable').click()`);
    await waitForExpression(view, `!document.querySelector('[data-testid="workbook-pivot-panel"]')`, "true");
    await view.click('button[aria-label="Undo"]');
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-name"]')?.value === 'Revenue'`, "true");
  } catch (error) {await captureFailure(view, "workbook-pivot-editor"); throw error;}
}, 30_000);

test("creates a PivotTable from the toolbar and restores it after reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-grid"]')`, "true");
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
      const clipboardData = new DataTransfer(); clipboardData.setData('text/plain', 'Month\\tSales\\nJan\\t10\\nFeb\\t20');
      grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData}));})()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await clickWorkbookButton(view, "Create PivotTable");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-insert-source"]')?.value.includes('A1:B3')`, "true");
    // The source picks from the grid: the dialog collapses to the source field's strip until Escape cancels the pick.
    await view.click('[data-testid="workbook-pivot-insert-source-pick"]');
    await waitForExpression(view, `!!document.querySelector('[role="dialog"][data-collapsed]') && !document.querySelector('[role="dialog"] button[type="submit"]')`, "true");
    const [x, y] = await view.evaluate(`(() => {const rect = document.querySelector('[data-testid="workbook-grid"]').getBoundingClientRect(); return [Math.round(rect.left + 300), Math.round(rect.top + 200)];})()`) as [number, number];
    await view.click(x, y);
    await waitForExpression(view, `/^[A-Z]+[0-9]+$/.test(document.querySelector('[data-testid="workbook-pivot-insert-source"]')?.value ?? '')`, "true");
    await Bun.write(new URL('../../../../.tmp/9cd/create-pivot-collapsed-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await pressKey(view, "Escape");
    await waitForExpression(view, `!document.querySelector('[role="dialog"][data-collapsed]') && document.querySelector('[data-testid="workbook-pivot-insert-source"]')?.value === "'Sheet1'!A1:B3"`, "true");
    // Recommended is the default layout: Month (2 distinct in 2 rows) stays out of Rows, Sales is summed.
    await waitForExpression(view, `document.querySelector('[role="dialog"] input[type="radio"][value="recommended"]')?.checked === true`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-create-dialog-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.click('[role="dialog"] button[type="submit"]');
    await waitForExpression(view, `!document.querySelector('[role="dialog"]') && document.querySelector('[data-testid="workbook-pivot-area-values"]')?.textContent.includes('Sum of Sales')`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-created-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await waitForExpression(view, `Array.from(document.querySelectorAll('button')).some(button => button.textContent === 'Pivot 1')`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.textContent === 'Pivot 1').click()`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-name"]')?.value === 'PivotTable1' && document.querySelector('[data-testid="workbook-pivot-area-values"]')?.textContent.includes('Sum of Sales')`, "true");
  } catch (error) {await captureFailure(view, "workbook-pivot-create"); throw error;}
}, 30_000);

test("groups dates through the panel and preserves grouping after reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await trackWorkbookWorkers(view);
    await view.evaluate(`(async () => {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = 'sheet-1';
      await session.execute({kind: 'cells.write', sheetId, writes: [['Date', 'Sales'], ['2024-01-01', '10'], ['2025-02-01', '20']]
        .flatMap((row, r) => row.map((input, col) => ({row: r + 10, col, input})))});
      const outcome = await session.execute({kind: 'pivot.create', name: 'Report', sheetId, anchor: {row: 0, col: 0},
        source: {kind: 'range', sheetId, range: {start: {row: 10, col: 0}, end: {row: 12, col: 1}}, fieldIds: ['date', 'sales'], refreshPolicy: 'manual'},
        definition: {rowFieldIds: ['date'], columnFieldIds: [], filters: [], measures: [{id: 'sales', sourceFieldId: 'sales', caption: 'Sales', summarizeBy: 'sum'}]}});
      if (outcome.status !== 'committed') throw new Error(JSON.stringify(outcome));
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Pivot.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-panel"]')`, "true");

    const selector = '[data-testid="workbook-pivot-date-grouping-date"]';
    await revealPivotItemEditor(view, selector);
    await revealPivotItemEditor(view, selector);
    for (const key of ['yearsMonths', 'years', 'none', 'yearsMonths']) {
      await view.evaluate(`(() => {const select = document.querySelector('${selector}'); select.value = '${key}'; select.dispatchEvent(new Event('change', {bubbles: true}));})()`);
      await waitForExpression(view, `document.querySelector('${selector}')?.value === '${key}'`, "true");
      await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    }
    await view.evaluate(`document.querySelector('${selector}').scrollIntoView({block: 'center'})`);
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-date-grouping-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await revealPivotItemEditor(view, selector);
    await waitForExpression(view, `document.querySelector('${selector}')?.value === 'yearsMonths' && !!document.querySelector('[data-pivot-editors~="workbook-pivot-axis-presentation-date:date-group:month"]')`, "true");
  } catch (error) {await captureFailure(view, "workbook-pivot-date-grouping"); throw error;}
}, 30_000);

test("groups numeric intervals through the panel and restores them after reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await trackWorkbookWorkers(view);
    await view.evaluate(`(async () => {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = 'sheet-1';
      await session.execute({kind: 'cells.write', sheetId, writes: [['Age', 'Sales'], ['5', '10'], ['15', '20']]
        .flatMap((row, r) => row.map((input, col) => ({row: r + 10, col, input})))});
      const outcome = await session.execute({kind: 'pivot.create', name: 'Report', sheetId, anchor: {row: 0, col: 0},
        source: {kind: 'range', sheetId, range: {start: {row: 10, col: 0}, end: {row: 12, col: 1}}, fieldIds: ['age', 'sales'], refreshPolicy: 'manual'},
        definition: {rowFieldIds: ['age'], columnFieldIds: [], filters: [], measures: [{id: 'sales', sourceFieldId: 'sales', caption: 'Sales', summarizeBy: 'sum'}]}});
      if (outcome.status !== 'committed') throw new Error(JSON.stringify(outcome));
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Pivot.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-panel"]')`, "true");

    const selector = '[data-testid="workbook-pivot-numeric-grouping-age"]';
    await openPanelSection(view, selector);
    await view.evaluate(`(() => {const inputs = document.querySelectorAll('${selector} input');
      ['0', '30', '20'].forEach((value, index) => {Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(inputs[index], value); inputs[index].dispatchEvent(new Event('input', {bubbles: true}));});})()`);
    await view.evaluate(`document.querySelector('${selector} form').dispatchEvent(new Event('submit', {bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `!!document.querySelector('[data-pivot-editors~="workbook-pivot-axis-presentation-age:numeric-group"]')`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`document.querySelector('${selector}').scrollIntoView({block: 'center'})`);
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-numeric-grouping-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await openPanelSection(view, selector);
    await waitForExpression(view, `document.querySelectorAll('${selector} input')[2]?.value === '20'`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('${selector} button')).find(button => button.textContent === 'Clear grouping').click()`);
    await waitForExpression(view, `!!document.querySelector('[data-pivot-editors~="workbook-pivot-axis-presentation-age"]') && JSON.stringify(Array.from(document.querySelectorAll('${selector} input')).map(input=>input.value)) === '["5","15","1"]'`, "true");
  } catch (error) {await captureFailure(view, "workbook-pivot-numeric-grouping"); throw error;}
}, 30_000);

test("creates and renames a manual group and restores it after reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await trackWorkbookWorkers(view);
    await view.evaluate(`(async () => {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = 'sheet-1';
      await session.execute({kind: 'cells.write', sheetId, writes: [['Month', 'Sales'], ['Jan', '10'], ['Feb', '20']]
        .flatMap((row, r) => row.map((input, col) => ({row: r + 10, col, input})))});
      const outcome = await session.execute({kind: 'pivot.create', name: 'Report', sheetId, anchor: {row: 0, col: 0},
        source: {kind: 'range', sheetId, range: {start: {row: 10, col: 0}, end: {row: 12, col: 1}}, fieldIds: ['month', 'sales'], refreshPolicy: 'manual'},
        definition: {rowFieldIds: ['month'], columnFieldIds: [], filters: [], measures: [{id: 'sales', sourceFieldId: 'sales', caption: 'Sales', summarizeBy: 'sum'}]}});
      if (outcome.status !== 'committed') throw new Error(JSON.stringify(outcome));
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Pivot.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-panel"]')`, "true");

    const selector = '[data-testid="workbook-pivot-manual-grouping-month"]';
    await openPanelSection(view, selector);
    await waitForExpression(view, `document.querySelectorAll('${selector} input[type="checkbox"]').length === 2`, "true");
    await view.evaluate(`(() => {const input = document.querySelectorAll('${selector} input:not([type="checkbox"])')[1];
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'Quarter'); input.dispatchEvent(new Event('input', {bubbles: true}));
      document.querySelectorAll('${selector} input[type="checkbox"]').forEach(input => input.click());})()`);
    await view.evaluate(`document.querySelectorAll('${selector} form')[1].dispatchEvent(new Event('submit', {bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `!!document.querySelector('[data-pivot-editors~="workbook-pivot-axis-presentation-month:manual-group"]')`, "true");
    await waitForExpression(view, `!document.querySelector('[data-testid="workbook-pivot-panel"] fieldset').disabled && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`(() => {const input = document.querySelectorAll('${selector} input:not([type="checkbox"])')[1];
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'First quarter'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await view.evaluate(`document.querySelector('${selector} form').dispatchEvent(new Event('submit', {bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`document.querySelector('${selector}').scrollIntoView({block: 'center'})`);
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-manual-grouping-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await openPanelSection(view, selector);
    await waitForExpression(view, `document.querySelectorAll('${selector} input:not([type="checkbox"])')[1]?.value === 'First quarter'`, "true");
    await view.evaluate(`Array.from(document.querySelectorAll('${selector} button')).find(button => button.textContent === 'Ungroup').click()`);
    await waitForExpression(view, `document.querySelectorAll('${selector} input[type="checkbox"]').length === 2 && !!document.querySelector('[data-pivot-editors~="workbook-pivot-axis-presentation-month"]')`, "true");
  } catch (error) {await captureFailure(view, "workbook-pivot-manual-grouping"); throw error;}
}, 30_000);

test("moves a report through the panel and persists its destination", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await trackWorkbookWorkers(view);
    await view.evaluate(`(async () => {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = 'sheet-1';
      await session.execute({kind: 'cells.write', sheetId, writes: [['Month', 'Sales'], ['Jan', '10'], ['Feb', '20']]
        .flatMap((row, r) => row.map((input, col) => ({row: r + 10, col, input})))});
      const outcome = await session.execute({kind: 'pivot.create', name: 'Report', sheetId, anchor: {row: 0, col: 0},
        source: {kind: 'range', sheetId, range: {start: {row: 10, col: 0}, end: {row: 12, col: 1}}, fieldIds: ['month', 'sales'], refreshPolicy: 'manual'},
        definition: {rowFieldIds: ['month'], columnFieldIds: [], filters: [], measures: [{id: 'sales', sourceFieldId: 'sales', caption: 'Sales', summarizeBy: 'sum'}]}});
      if (outcome.status !== 'committed') throw new Error(JSON.stringify(outcome));
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Pivot.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-panel"]')`, "true");

    const selector = '[data-testid="workbook-pivot-placement"]';
    await openPanelSection(view, selector);
    await view.evaluate(`(() => {const input = document.querySelector('${selector} input');
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'F2'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await view.evaluate(`document.querySelector('${selector} form').dispatchEvent(new Event('submit', {bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'F2'`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-move-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="active-cell-label"]')`, "true");
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="active-cell-label"]'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'F2'); input.dispatchEvent(new Event('input', {bubbles: true}));
      input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
    await openPanelSection(view, selector);
    await waitForExpression(view, `document.querySelector('${selector} input')?.value === 'F2'`, "true");
  } catch (error) {await captureFailure(view, "workbook-pivot-move"); throw error;}
}, 30_000);

test("duplicates a report through the panel and persists both reports", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await trackWorkbookWorkers(view);
    await view.evaluate(`(async () => {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = 'sheet-1';
      await session.execute({kind: 'cells.write', sheetId, writes: [['Month', 'Sales'], ['Jan', '10'], ['Feb', '20']]
        .flatMap((row, r) => row.map((input, col) => ({row: r + 10, col, input})))});
      const outcome = await session.execute({kind: 'pivot.create', name: 'Report', sheetId, anchor: {row: 0, col: 0},
        source: {kind: 'range', sheetId, range: {start: {row: 10, col: 0}, end: {row: 12, col: 1}}, fieldIds: ['month', 'sales'], refreshPolicy: 'manual'},
        definition: {rowFieldIds: ['month'], columnFieldIds: [], filters: [], measures: [{id: 'sales', sourceFieldId: 'sales', caption: 'Sales', summarizeBy: 'sum'}]}});
      if (outcome.status !== 'committed') throw new Error(JSON.stringify(outcome));
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Pivot.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-panel"]')`, "true");

    const selector = '[data-testid="workbook-pivot-duplicate"]';
    await openPanelSection(view, selector);
    await view.evaluate(`(() => {const input = document.querySelectorAll('${selector} input')[1];
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'F2'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await view.evaluate(`document.querySelector('${selector} form').dispatchEvent(new Event('submit', {bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'F2'`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-duplicate-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="active-cell-label"]')`, "true");
    await view.evaluate(`(() => {const input = document.querySelector('[data-testid="active-cell-label"]'); input.focus();
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'F2'); input.dispatchEvent(new Event('input', {bubbles: true}));
      input.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}));})()`);
    await openPanelSection(view, '[data-testid="workbook-pivot-placement"]');
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-pivot-placement"] input')?.value === 'F2' && document.querySelector('[data-testid="workbook-pivot-name"]')?.value === 'PivotTable1'`, "true");
    const ui = await openWorkbookBrowser(view,origin), saved = await ui.document();
    expect(Object.values(saved.pivotTables).map(report=>({name:report.name,anchor:report.anchor}))).toEqual([
      {name:'Report',anchor:{row:0,col:0}},{name:'PivotTable1',anchor:{row:1,col:5}},
    ]);
    expect(Object.keys(saved.pivotSources)).toHaveLength(1);
  } catch (error) {await captureFailure(view, "workbook-pivot-duplicate"); throw error;}
}, 30_000);

test("changes a report source and preserves it after reload", async () => {
  await ensureWebviewTmpDir();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  try {
    await view.navigate(origin + "/");
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-open-file"]')`, "true");
    await trackWorkbookWorkers(view);
    await view.evaluate(`(async () => {
      const {createWorkbookSession} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/session/src/runtime.ts');
      const {RuntimeMsheetFormatAdapter} = await import('/@fs${resolve(ROOT_DIR, "../..")}/packages/msheet-format/src/runtime-msheet-adapter.ts');
      const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = 'sheet-1';
      await session.execute({kind: 'cells.write', sheetId, writes: [['Month', 'Sales'], ['Jan', '10'], ['Feb', '20']]
        .flatMap((row, r) => row.map((input, col) => ({row: r + 10, col, input})))});
      const outcome = await session.execute({kind: 'pivot.create', name: 'Report', sheetId, anchor: {row: 0, col: 0},
        source: {kind: 'range', sheetId, range: {start: {row: 10, col: 0}, end: {row: 12, col: 1}}, fieldIds: ['month', 'sales'], refreshPolicy: 'manual'},
        definition: {rowFieldIds: ['month'], columnFieldIds: [], filters: [], measures: [{id: 'sales', sourceFieldId: 'sales', caption: 'Sales', summarizeBy: 'sum'}]}});
      if (outcome.status !== 'committed') throw new Error(JSON.stringify(outcome));
      await session.execute({kind: 'cells.write', sheetId, writes: [['Sales', 'Month'], ['50', 'Mar'], ['60', 'Apr']]
        .flatMap((row, r) => row.map((input, col) => ({row: r + 15, col, input})))});
      const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(session.snapshot().workbook.document()); session.dispose();
      const input = document.querySelector('[data-testid="workbook-open-file"]'), files = new DataTransfer();
      files.items.add(new File([bytes], 'Pivot.msheet')); input.files = files.files; input.dispatchEvent(new Event('change', {bubbles: true}));
    })()`);
    await waitForExpression(view, `!!document.querySelector('[data-testid="workbook-pivot-panel"]')`, "true");

    const selector = '[data-testid="workbook-pivot-source"]';
    await openPanelSection(view, selector);
    await view.evaluate(`(() => {const input = document.querySelector('${selector} input:not([type="checkbox"])');
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, 'A16:B18'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
    await view.evaluate(`document.querySelector('${selector} form').dispatchEvent(new Event('submit', {bubbles: true, cancelable: true}))`);
    await waitForExpression(view, `document.querySelector('${selector} input:not([type="checkbox"])')?.value === 'A16:B18'
      && !Array.from(document.querySelectorAll('${selector} form button')).some(button => button.textContent === 'Cancel')
      && document.querySelector('${selector} input[type="checkbox"]')?.matches(':enabled')
      && !document.querySelector('[role="alert"]')`, "true");
    await view.evaluate(`document.querySelector('${selector} input[type="checkbox"]').click()`);
    await waitForExpression(view, `document.querySelector('${selector} input[type="checkbox"]')?.checked === true`, "true");
    await waitForExpression(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`, "true");
    await view.evaluate(`document.querySelector('${selector}').scrollIntoView({block: 'center'})`);
    await Bun.write(new URL('../../../../.tmp/workbook-pivot-source-browser.png', import.meta.url), await view.screenshot({format: "png"}));
    await view.navigate(origin + "/");
    await openPanelSection(view, selector);
    await waitForExpression(view, `document.querySelector('${selector} input:not([type="checkbox"])')?.value === 'A16:B18' && document.querySelector('${selector} input[type="checkbox"]')?.checked === true`, "true");
  } catch (error) {await captureFailure(view, "workbook-pivot-source"); throw error;}
}, 30_000);
