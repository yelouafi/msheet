import {readNativeTestFile} from "../../../../packages/msheet-format/src/__tests__/helpers/native-test-file";
import {afterAll, beforeAll, expect, test} from "bun:test";
import {resolve} from "node:path";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {pageShortcutTitle} from "./workbook-shortcut-labels";
import {formulaEditingScenarios} from "./workbook-formula-editing-behavior";
import {tableScenarios} from "./workbook-table-behavior";
import {filterNavigationScenarios, filterApplyScenarios} from "./workbook-filter-behavior";
import {artifacts, clickToolbarControl, wait, readSavedBytes, readRecord, writeRecord, startReleaseServer} from "./runtime-release-helpers";

let server: ReturnType<typeof Bun.serve>, origin: string;
beforeAll(async () => {
  ({server, origin} = await startReleaseServer());
});
afterAll(() => server?.stop(true));

for (const [name, exercise] of formulaEditingScenarios) test(`compiled formula editing: ${name}`, async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exercise(view, origin);
}, 25_000);

for (const [name, exercise] of tableScenarios) test(`compiled tables: ${name}`, async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exercise(view, origin);
}, 25_000);

for (const [name, exercise] of [...filterNavigationScenarios, ...filterApplyScenarios]) test(`compiled filter navigation: ${name}`, async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await exercise(view, origin);
}, 25_000);

test("compiled wrapping expands the row in one save and restores exact dimensions through history", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const text = "one two three four five six seven eight nine ten";
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', ${JSON.stringify(text)});
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ${JSON.stringify(text)} && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  const saved = async () => {
    const bytes = await readSavedBytes(view); expect(bytes).not.toBeNull();
    return (await new RuntimeMsheetFormatAdapter({}).import(bytes!)).document;
  };
  const before = await saved(), saves = await view.evaluate(`window.__releaseWorkers.saves`);
  expect(before.sheets["sheet-1"].rowHeights[0]).toBeUndefined();
  await clickToolbarControl(view, 'button[aria-label="Text wrapping"][aria-haspopup="menu"]');
  await view.evaluate(`Array.from(document.querySelector('[role="menu"][aria-label="Text wrapping"]').querySelectorAll('button')).find(button => button.textContent.trim() === 'Wrap').click()`);
  await wait(view, `document.querySelector('[role="menu"][aria-label="Text wrapping"] button[aria-checked="true"]')?.textContent.trim() === 'Wrap' && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && window.__releaseWorkers.saves > ${saves}`);
  const wrapped = await saved();
  await Bun.write(resolve(artifacts, "workbook-automatic-row-height-browser.png"), await view.screenshot({format: "png"}));
  expect(wrapped.sheets["sheet-1"].rowHeights[0]).toBeGreaterThan(24);
  expect(await view.evaluate(`window.__releaseWorkers.saves`)).toBe(Number(saves) + 1);
  // A real editor uses the same measured geometry as the committed canvas row.
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'F2', bubbles: true}));})()`);
  await wait(view, `!!document.querySelector('textarea[aria-label="Cell editor"]')`);
  expect(await view.evaluate(`Number.parseFloat(document.querySelector('textarea[aria-label="Cell editor"]').style.height)`)).toBe(wrapped.sheets["sheet-1"].rowHeights[0]);
  await view.evaluate(`document.querySelector('textarea[aria-label="Cell editor"]').dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true}))`);
  await wait(view, `!document.querySelector('textarea[aria-label="Cell editor"]')`);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[role="menu"][aria-label="Text wrapping"] button[aria-checked="true"]')?.textContent.trim() === 'Overflow' && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  expect(await saved()).toEqual(before);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('[role="menu"][aria-label="Text wrapping"] button[aria-checked="true"]')?.textContent.trim() === 'Wrap' && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  expect(await saved()).toEqual(wrapped);
  await view.navigate(origin);
  await wait(view, `document.querySelector('[role="menu"][aria-label="Text wrapping"] button[aria-checked="true"]')?.textContent.trim() === 'Wrap'`);
  expect(await saved()).toEqual(wrapped);
  expect(await view.evaluate(`!!document.querySelector('[role="alert"]')`)).toBe(false);
}, 30_000);

test("compiled initial and font-loaded row reflow saves geometry without adding undo steps", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  const text = "i".repeat(80);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: text}]});
  await runtime.execute({kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    format: {wrapStyle: "wrap", fontFamily: "ReflowBrowserFixture"}});
  expect(runtime.snapshot().sheet("sheet-1").rowHeights[0]).toBeUndefined();
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes));
  await view.navigate(origin);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ${JSON.stringify(text)} && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && window.__releaseWorkers.saves > 0`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const initial = await saved(), height = initial.sheets["sheet-1"].rowHeights[0];
  expect(height).toBeGreaterThan(24);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`)).toBe(true);
  const saves = await view.evaluate(`window.__releaseWorkers.saves`);
  await view.evaluate(`(async () => {
    const style = document.createElement('style'); style.textContent = '@font-face {font-family: ReflowBrowserFixture; src: url(/fixtures/row-reflow.woff)}';
    document.head.appendChild(style);
    const probe = document.createElement('span'); probe.style.fontFamily = 'ReflowBrowserFixture';
    probe.style.position = 'fixed'; probe.style.visibility = 'hidden'; probe.textContent = 'iiii';
    document.body.appendChild(probe); probe.getBoundingClientRect();
    await document.fonts.ready; probe.remove();
    if (!document.fonts.check('13px ReflowBrowserFixture')) throw new Error('Fixture font did not load');
  })()`);
  await wait(view, `window.__releaseWorkers.saves > ${saves} && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  const reflowed = await saved();
  expect(reflowed.sheets["sheet-1"].rowHeights[0]).toBeGreaterThan(height!);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`)).toBe(true);
  expect(await view.evaluate(`window.__releaseWorkers.saves`)).toBe(Number(saves) + 1);
  await Bun.write(resolve(artifacts, "workbook-font-reflow-browser.png"), await view.screenshot({format: "png"}));
  // One actual edit is still one undo step after both lifecycle refreshes.
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', 'short');
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'short' && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  const edited = await saved();
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ${JSON.stringify(text)} && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  expect(await saved()).toEqual(reflowed);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`)).toBe(true);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === 'short' && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  expect(await saved()).toEqual(edited);
  expect(await view.evaluate(`!!document.querySelector('[role="alert"]')`)).toBe(false);
}, 30_000);

test("compiled undo remeasures older font geometry in one save and preserves redo", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  const original = "i".repeat(80), shorter = "i".repeat(20);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: original}]});
  await runtime.execute({kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}],
    format: {wrapStyle: "wrap", fontFamily: "ReflowBrowserFixture"}});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes));
  await view.navigate(origin);
  const settled = (text: string) => wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ${JSON.stringify(text)} && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  await settled(original); await wait(view, `window.__releaseWorkers.saves > 0`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const initial = await saved();
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', ${JSON.stringify(shorter)});
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  await settled(shorter);
  const beforeFontSaves = await view.evaluate(`window.__releaseWorkers.saves`);
  await view.evaluate(`(async () => {
    const style = document.createElement('style'); style.textContent = '@font-face {font-family: ReflowBrowserFixture; src: url(/fixtures/row-reflow.woff)}';
    document.head.appendChild(style);
    const probe = document.createElement('span'); probe.style.fontFamily = 'ReflowBrowserFixture';
    probe.style.position = 'fixed'; probe.style.visibility = 'hidden'; probe.textContent = 'iiii';
    document.body.appendChild(probe); probe.getBoundingClientRect(); await document.fonts.ready; probe.remove();
  })()`);
  await wait(view, `window.__releaseWorkers.saves > ${beforeFontSaves}`); await settled(shorter);
  const edited = await saved(), beforeUndoSaves = await view.evaluate(`window.__releaseWorkers.saves`);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await settled(original);
  const undone = await saved(), newHeight = undone.sheets["sheet-1"].rowHeights[0];
  expect(newHeight).toBeGreaterThan(initial.sheets["sheet-1"].rowHeights[0]!);
  expect(undone).toEqual({...initial, results: {...initial.results, automaticRows: [{sheetId: "sheet-1", row: 0, baseSize: null, size: newHeight}]}, sheets: {...initial.sheets, "sheet-1": {...initial.sheets["sheet-1"], rowHeights: {0: newHeight}}}});
  expect(await view.evaluate(`window.__releaseWorkers.saves`)).toBe(Number(beforeUndoSaves) + 1);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`)).toBe(true);
  await Bun.write(resolve(artifacts, "workbook-undo-font-reflow-browser.png"), await view.screenshot({format: "png"}));
  const beforeRedoSaves = await view.evaluate(`window.__releaseWorkers.saves`);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await settled(shorter); expect(await saved()).toEqual(edited);
  expect(await view.evaluate(`window.__releaseWorkers.saves`)).toBe(Number(beforeRedoSaves) + 1);
  expect(await view.evaluate(`!!document.querySelector('[role="alert"]')`)).toBe(false);
}, 30_000);

test("compiled native reload retains automatic row minimum through shrink undo and redo", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  const original = "wrapped text ".repeat(16), shorter = "short";
  await runtime.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 40}]});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: original}]});
  await runtime.execute({kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], format: {wrapStyle: "wrap"}});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes));
  await view.navigate(origin);
  const settled = (text: string) => wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === ${JSON.stringify(text)} && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  await settled(original); await wait(view, `window.__releaseWorkers.saves > 0`);
  const expanded = await saved();
  expect(expanded.sheets["sheet-1"].rowHeights[0]).toBeGreaterThan(40);
  expect(expanded.results.automaticRows).toEqual([{sheetId: "sheet-1", row: 0, baseSize: 40, size: expanded.sheets["sheet-1"].rowHeights[0]}]);
  await view.navigate(origin); await settled(original);
  expect(await saved()).toEqual(expanded);
  const beforeEdit = Number(await view.evaluate(`window.__releaseWorkers.saves`));
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', ${JSON.stringify(shorter)});
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  await settled(shorter);
  const shrunk = await saved(); expect(shrunk.sheets["sheet-1"].rowHeights[0]).toBe(40);
  expect(shrunk.results.automaticRows).toBeUndefined();
  expect(Number(await view.evaluate(`window.__releaseWorkers.saves`))).toBe(beforeEdit + 1);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await settled(original); expect(await saved()).toEqual(expanded);
  expect(Number(await view.evaluate(`window.__releaseWorkers.saves`))).toBe(beforeEdit + 2);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await settled(shorter); expect(await saved()).toEqual(shrunk);
  expect(Number(await view.evaluate(`window.__releaseWorkers.saves`))).toBe(beforeEdit + 3);
}, 30_000);

test("compiled color pickers apply presets remember custom colors and reset", async () => {
  const adapter = new RuntimeMsheetFormatAdapter({});
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  await clickToolbarControl(view, 'button[aria-label="Text color"]');
  await wait(view, `!!document.querySelector('[aria-label="Use text color #34a853"]')`);
  await view.evaluate(`document.querySelector('[aria-label="Use text color #34a853"]').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  expect((await saved()).sheets["sheet-1"].cells[0].data.format?.textColor).toBe("#34a853");
  await clickToolbarControl(view, 'button[aria-label="Text color"]');
  await wait(view, `!!document.querySelector('[data-testid="text-color-more-input"]')`);
  await view.evaluate(`(() => {const input = document.querySelector('[data-testid="text-color-more-input"]'); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, '#123456'); input.dispatchEvent(new Event('input', {bubbles: true})); input.dispatchEvent(new Event('change', {bubbles: true}));})()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && !document.querySelector('[data-testid="text-color-more-input"]')`);
  expect((await saved()).customColors).toContain("#123456");
  await clickToolbarControl(view, 'button[aria-label="Background color"]');
  await wait(view, `!!document.querySelector('[aria-label="Use background color #123456"]')`);
  expect(await view.evaluate(`document.querySelector('[aria-label="Use background color #123456"]').getBoundingClientRect().width > 0`)).toBe(true);
  await Bun.write(resolve(artifacts, "workbook-custom-color-picker.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`document.querySelector('[aria-label="Use background color #123456"]').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  expect((await saved()).sheets["sheet-1"].cells[0].data.format?.bgColor).toBe("#123456");
  await clickToolbarControl(view, 'button[aria-label="Background color"]');
  await wait(view, `!!document.querySelector('[role="menu"]:not([hidden])')`);
  await view.evaluate(`Array.from(document.querySelectorAll('[role="menu"] button')).find(button => button.textContent === 'Reset').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  expect((await saved()).sheets["sheet-1"].cells[0].data.format?.bgColor).toBeUndefined();
}, 20_000);

test("compiled conditional formatting retains drag references and persists new-rule priority with history", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "9"}]});
  await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bgColor: "#0000ff"}}});
  const initial = runtime.snapshot().document(), seed = await adapter.export(initial); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '9'`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const panel = '[data-testid="workbook-conditional-format-panel"]';
  const clickText = async (text: string, root = panel) => {
    const lookup = `Array.from(document.querySelector(${JSON.stringify(root)})?.querySelectorAll('button') ?? []).find(button => (button.getAttribute("aria-label") ?? button.textContent.trim()) === ${JSON.stringify(text)})`;
    await wait(view, `!!(${lookup})`); await view.evaluate(`(${lookup}).click()`);
  };
  await clickToolbarControl(view, '[data-testid="workbook-conditional-format-open"]');
  await wait(view, `document.activeElement?.getAttribute("data-testid") === "workbook-grid"`);
  await clickText("New rule");
  await view.evaluate(`(() => {const input = document.querySelector(${JSON.stringify(panel + ' input[aria-label="Threshold"]')}); Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set.call(input, '3'); input.dispatchEvent(new Event('input', {bubbles: true}));})()`);
  const beforeSaves = await view.evaluate(`window.__releaseWorkers.saves`);
  await clickText("Add rule");
  await wait(view, `document.querySelectorAll(${JSON.stringify(panel + ' button[aria-label^="Edit rule"]')}).length === 2 && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  const after = await saved();
  expect(after.sheets["sheet-1"].conditionalFormats?.map(rule => [rule.id, rule.priority])).toEqual([["rule-2", 0], ["rule-1", 1]]);
  expect(await view.evaluate(`window.__releaseWorkers.saves`)).toBe(Number(beforeSaves) + 1);
  await clickText("Undo", "body"); await wait(view, `document.querySelectorAll(${JSON.stringify(panel + ' button[aria-label^="Edit rule"]')}).length === 1 && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  expect(await saved()).toEqual(initial);
  await clickText("Redo", "body"); await wait(view, `document.querySelectorAll(${JSON.stringify(panel + ' button[aria-label^="Edit rule"]')}).length === 2 && document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  expect(await saved()).toEqual(after);
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await clickToolbarControl(view, '[data-testid="workbook-conditional-format-open"]');
  await wait(view, `document.querySelectorAll(${JSON.stringify(panel + ' button[aria-label^="Edit rule"]')}).length === 2`);
  await clickText("New rule"); await view.click('[data-testid="conditional-format-rule-family-select"]');
  await clickText("Formula", '[data-testid="conditional-format-rule-family-menu"]');
  await view.click('[data-testid="conditional-format-rule-option-select"]');
  await clickText("Custom formula is", '[data-testid="conditional-format-rule-option-menu"]');
  await view.click(panel + ' input[aria-label="Formula"]');
  // With the field focused, dragging on the grid picks (Excel's RefEdit); the live reference shows until Enter.
  const drag = async (start: [number, number], end: [number, number]) => {
    for (const [type, point] of [["pointerdown", start], ["pointermove", end], ["pointerup", end]] as const) {
      await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect(); grid.dispatchEvent(new PointerEvent(${JSON.stringify(type)}, {bubbles: true, cancelable: true, pointerId: 7, pointerType: 'mouse', isPrimary: true, button: 0, buttons: ${type === "pointerup" ? 0 : 1}, clientX: rect.left + ${60 + point[1] * 100}, clientY: rect.top + ${34 + point[0] * 24}}));})()`);
    }
  };
  await drag([0, 1], [1, 2]);
  await wait(view, `document.querySelector(${JSON.stringify(panel + ' input[aria-label="Formula"]')})?.value === '=B1:C2'`);
  expect(await view.evaluate(`document.querySelector(${JSON.stringify(panel + ' input[aria-label="Apply to range"]')}).value`)).toBe("A1");
  await drag([0, 0], [1, 0]);
  await wait(view, `document.querySelector(${JSON.stringify(panel + ' input[aria-label="Formula"]')})?.value === '=A1:A2'`);
  await view.evaluate(`document.body.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter', bubbles: true, cancelable: true}))`);
  await wait(view, `document.querySelector(${JSON.stringify(panel + ' input[aria-label="Formula"]')})?.getAttribute('data-picking') === 'false'`);
  expect(await view.evaluate(`document.querySelector(${JSON.stringify(panel + ' input[aria-label="Formula"]')}).value`)).toBe("=A1:A2");
  // The pick restores the selection it began from.
  await wait(view, `document.querySelector('[data-testid="active-cell-label"]')?.value === 'A1'`);
  await Bun.write(resolve(artifacts, "workbook-conditional-format-reference.png"), await view.screenshot({format: "png"}));
}, 30_000);

test("compiled Ctrl and Command drags preserve disjoint cell and header ranges through formatting history", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const gesture = async (start: [number, number], end: [number, number], modifier: "ctrlKey" | "metaKey") => {
    for (const [type, point] of [["pointerdown", start], ["pointermove", end], ["pointerup", end]] as const) {
      await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect(); grid.dispatchEvent(new PointerEvent(${JSON.stringify(type)}, {bubbles: true, cancelable: true, pointerId: 9, pointerType: 'mouse', isPrimary: true, button: 0, buttons: ${type === "pointerup" ? 0 : 1}, ${modifier}: true, clientX: rect.left + ${point[0]}, clientY: rect.top + ${point[1]}}));})()`);
    }
  };
  await gesture([260, 82], [360, 106], "ctrlKey"); // Add C3:D4 to A1.
  await gesture([460, 12], [460, 12], "metaKey"); // Add column E.
  await gesture([25, 178], [25, 178], "ctrlKey"); // Add row 7.
  await Bun.write(resolve(artifacts, "workbook-disjoint-selection.png"), await view.screenshot({format: "png"}));
  await clickToolbarControl(view, `button[aria-label="${await pageShortcutTitle(view, "Bold", "format-bold")}"]`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const after = await saved(), expected = new Set(["0,0", "2,2", "2,3", "3,2", "3,3"]);
  for (let row = 0; row < 20; row++) expected.add(`${row},4`);
  for (let col = 0; col < 10; col++) expected.add(`6,${col}`);
  const restored = loadWorkbookRuntime(after, {}, error => {throw error;}), styled: string[] = [];
  expect(restored.status).toBe("loaded"); if (restored.status !== "loaded") throw Error(restored.message);
  try {
    for (let row = 0; row < 20; row++) for (let col = 0; col < 10; col++)
      if (restored.runtime.snapshot().format("sheet-1", {row, col}).format?.bold) styled.push(`${row},${col}`);
    expect(styled.sort()).toEqual([...expected].sort());
  } finally {restored.runtime.dispose();}
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  expect((await saved()).sheets["sheet-1"].cells).toEqual([]);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').disabled`);
  expect(await saved()).toEqual(after);
}, 20_000);

test("compiled selected-column resize previews before one saved undoable commit", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const pointer = async (type: string, x: number, ctrlKey = false) => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect(); grid.dispatchEvent(new PointerEvent(${JSON.stringify(type)}, {bubbles: true, cancelable: true, pointerId: 9, pointerType: 'mouse', isPrimary: true, button: 0, buttons: ${type === "pointerup" ? 0 : 1}, ctrlKey: ${ctrlKey}, clientX: rect.left + ${x}, clientY: rect.top + 12}));})()`);
  };
  for (const [x, add] of [[160, false], [360, true]] as const) {
    await pointer("pointerdown", x, add); await pointer("pointerup", x, add);
  }
  await pointer("pointerdown", 450); await pointer("pointermove", 470);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-resize-preview"]')?.style.left`)).toBe("470px");
  expect(await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`)).toBe(true);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-resize-size"]')?.textContent`)).toBe("120px");
  await Bun.write(resolve(artifacts, "workbook-selected-resize.png"), await view.screenshot({format: "png"}));
  await pointer("pointerup", 470);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && !Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const after = await saved();
  expect(after.sheets["sheet-1"].columnWidths).toEqual({1: 120, 3: 120});
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  expect((await saved()).sheets["sheet-1"].columnWidths).toEqual({});
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').disabled`);
  expect(await saved()).toEqual(after);
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  expect(await saved()).toEqual(after);
}, 20_000);

test("compiled header double-click auto-fits disjoint columns and multiline rows with saved history", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "B"}, {row: 0, col: 2, input: "A somewhat longer value"}, {row: 2, col: 1, input: "line1\nline2"}]});
  await runtime.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 0, size: 260}, {index: 2, size: 260}]});
  await runtime.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 2, size: 80}]});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const event = async (type: string, x: number, y: number, ctrlKey = false) => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect(); grid.dispatchEvent(new ${type === "dblclick" ? "MouseEvent" : "PointerEvent"}(${JSON.stringify(type)}, {bubbles: true, cancelable: true, pointerId: 9, pointerType: 'mouse', isPrimary: true, button: 0, buttons: ${type === "pointerdown" ? 1 : 0}, ctrlKey: ${ctrlKey}, clientX: rect.left + ${x}, clientY: rect.top + ${y}}));})()`);
  };
  for (const [x, add] of [[60, false], [420, true]] as const) {
    await event("pointerdown", x, 12, add); await event("pointerup", x, 12, add);
  }
  await event("dblclick", 310, 12);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && !Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const columns = await saved();
  expect(columns.sheets["sheet-1"].columnWidths[0]).toBe(30);
  expect(columns.sheets["sheet-1"].columnWidths[2]).toBeGreaterThan(100);
  expect(columns.sheets["sheet-1"].columnWidths[2]).toBeLessThan(260);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  expect((await saved()).sheets["sheet-1"].columnWidths).toEqual({0: 260, 2: 260});
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').disabled`);
  expect(await saved()).toEqual(columns);
  await event("dblclick", 25, 152);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved'`);
  // The save worker can finish after the event resolves; wait for the actual stored dimension.
  let after = await saved();
  for (let attempt = 0; after.sheets["sheet-1"].rowHeights[2] !== 44 && attempt < 100; attempt++) {await Bun.sleep(20); after = await saved();}
  expect(after.sheets["sheet-1"].rowHeights[2]).toBe(44);
  await Bun.write(resolve(artifacts, "workbook-header-auto-fit.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && !Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').disabled`);
  expect(await saved()).toEqual(columns);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').disabled`);
  expect(await saved()).toEqual(after);
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  expect(await saved()).toEqual(after);
}, 20_000);

test("compiled rapid off-grid selection and formula autofill preserve validation and history", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=B1"}, {row: 0, col: 1, input: "7"}, {row: 1, col: 1, input: "9"}]});
  await runtime.execute({kind: "dataValidation.create", sheetId: "sheet-1", definition: {
    ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: false, invalidBehavior: "reject",
    condition: {kind: "customFormula", formula: "=A1=B1", formulaAnchor: {row: 0, col: 0}},
  }});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const saved = async () => (await adapter.import((await readSavedBytes(view))!)).document;
  const before = await saved();
  const drag = async (start: [number, number], end: [number, number]) => {
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
      for (const [type, point] of [['pointerdown', ${JSON.stringify(start)}], ['pointermove', ${JSON.stringify(end)}], ['pointerup', ${JSON.stringify(end)}]])
        grid.dispatchEvent(new PointerEvent(type, {bubbles: true, cancelable: true, pointerId: 8, pointerType: 'mouse', isPrimary: true, button: 0, buttons: type === 'pointerup' ? 0 : 1, clientX: rect.left + point[0], clientY: rect.top + point[1]}));})()`);
  };
  await drag([60, 30], [1600, 1000]); // All events precede the next animation frame.
  await clickToolbarControl(view, `button[aria-label="${await pageShortcutTitle(view, "Bold", "format-bold")}"]`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && !Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  const selected = loadWorkbookRuntime(await saved(), {}, () => {});
  expect(selected.status).toBe("loaded"); if (selected.status !== "loaded") throw Error(selected.message);
  try {
    let count = 0;
    for (let row = 0; row < 20; row++) for (let col = 0; col < 10; col++) if (selected.runtime.snapshot().format("sheet-1", {row, col}).format?.bold) count++;
    expect(count).toBe(200);
  } finally {selected.runtime.dispose();}
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  expect(await saved()).toEqual(before);
  await drag([60, 30], [60, 30]);
  await drag([149, 47], [149, 54]);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && !Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  const after = await saved(), loaded = loadWorkbookRuntime(after, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.input).toBe("=B2");
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 9});
    expect(loaded.runtime.snapshot().dataValidation("sheet-1", {row: 1, col: 0})?.rule.condition).toEqual({kind: "customFormula", formula: "=A2=B2", formulaAnchor: {row: 1, col: 0}});
  } finally {loaded.runtime.dispose();}
  await Bun.write(resolve(artifacts, "workbook-formula-autofill.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`);
  expect(await saved()).toEqual(before);
  await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').click()`);
  await wait(view, `document.querySelector('[data-testid="workbook-save-state"]')?.dataset.saveState === 'saved' && Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Redo').disabled`);
  expect(await saved()).toEqual(after);
}, 20_000);

test("compiled spill-child selection shows localized values in the formula bar without authoring inputs", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "={1.5,2.5;3.5,4.5}"}]});
  await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: " "}});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const before = await readRecord(view, "workbook-runtime-v2-autosave");
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
    for (const type of ['pointerdown', 'pointerup']) grid.dispatchEvent(new PointerEvent(type, {bubbles: true, cancelable: true, pointerId: 7, pointerType: 'mouse', isPrimary: true, button: 0, buttons: type === 'pointerdown' ? 1 : 0, clientX: rect.left + 160, clientY: rect.top + 54}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '4,5'`);
  expect(await view.evaluate(`document.querySelector('[data-testid="active-cell-label"]')?.value`)).toBe("B2");
  await Bun.write(resolve(artifacts, "workbook-spill-child-formula-bar.png"), await view.screenshot({format: "png"}));
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus(); grid.dispatchEvent(new KeyboardEvent('keydown', {key: 'ArrowLeft', bubbles: true}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '3,5'`);
  expect(await view.evaluate(`document.querySelector('[data-testid="active-cell-label"]')?.value`)).toBe("A2");
  expect(await view.evaluate(`Array.from(document.querySelectorAll('button')).find(button => button.getAttribute('aria-label') === 'Undo').disabled`)).toBe(true);
  expect(await readRecord(view, "workbook-runtime-v2-autosave")).toBe(before);
}, 20_000);

test("compiled temporal cells retain localized canvas text and grid pointers dismiss number formats", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {locale: "en-US"}}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "2/1/2024"}]});
  await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR"}});
  const seed = await adapter.export(runtime.snapshot().document()); runtime.dispose();
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin); await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await writeRecord(view, "workbook-runtime-v2-autosave", await readNativeTestFile(seed.bytes)); await view.navigate(origin + "?temporalTextProbe");
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  const before = await readRecord(view, "workbook-runtime-v2-autosave");
  for (const pointerType of ["mouse", "touch"]) {
    await clickToolbarControl(view, '[data-testid="workbook-number-format"]');
    await wait(view, `!!document.querySelector('[role="menu"][aria-label="Number format options"]')`);
    await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'), rect = grid.getBoundingClientRect();
      for (const type of ['pointerdown', 'pointerup']) grid.dispatchEvent(new PointerEvent(type, {bubbles: true, cancelable: true,
        pointerId: 7, pointerType: '${pointerType}', isPrimary: true, button: 0, buttons: type === 'pointerdown' ? 1 : 0, clientX: rect.left + 160, clientY: rect.top + 54}));})()`);
    await wait(view, `!document.querySelector('[role="menu"][aria-label="Number format options"]')`);
  }
  await wait(view, `window.__temporalText.includes('01/02/2024')`);
  expect(await view.evaluate(`window.__temporalText.includes('45323')`)).toBe(false);
  expect(await readRecord(view, "workbook-runtime-v2-autosave")).toBe(before);
  await Bun.write(resolve(artifacts, "workbook-temporal-display.png"), await view.screenshot({format: "png"}));
}, 20_000);

test("compiled context menu opens the full paste dialog and restores grid focus", async () => {
  await using view = new Bun.WebView({width: 1440, height: 900, dataStore: "ephemeral"});
  await view.navigate(origin);
  await wait(view, `!!document.querySelector('[data-testid="workbook-grid"]')`);
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]'); grid.focus();
    const data = new DataTransfer(); data.setData('text/plain', '2');
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: data}));})()`);
  await wait(view, `document.querySelector('textarea[aria-label="Formula bar"]')?.value === '2'`);
  await view.evaluate(`(() => {const grid = document.querySelector('[data-testid="workbook-grid"]');
    grid.dispatchEvent(new ClipboardEvent('copy', {bubbles: true, cancelable: true, clipboardData: new DataTransfer()}));
    const rect = grid.getBoundingClientRect();
    grid.dispatchEvent(new MouseEvent('contextmenu', {bubbles: true, cancelable: true, clientX: rect.left + 60, clientY: rect.top + 34}));})()`);
  await wait(view, `!!document.querySelector('[data-testid="workbook-context-pasteSpecial-trigger"]')`);
  await view.click('[data-testid="workbook-context-pasteSpecial-trigger"]');
  await wait(view, `!!document.querySelector('[data-testid="workbook-context-pasteSpecial.dialog"]')`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-context-pasteSpecial.dialog"]').disabled`)).toBe(false);
  await view.click('[data-testid="workbook-context-pasteSpecial.dialog"]');
  await wait(view, `!!document.querySelector('[data-testid="workbook-paste-special-dialog"]') && !document.querySelector('[data-testid="workbook-context-menu"]')`);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-paste-special-dialog"]').textContent`)).toContain('Copy A1 to A1');
  await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true, cancelable: true}))`);
  await wait(view, `!document.querySelector('[role="dialog"]') && document.activeElement?.getAttribute('data-testid') === 'workbook-grid'`);
  expect(await view.evaluate(`document.querySelector('textarea[aria-label="Formula bar"]').value`)).toBe('2');
}, 30_000);
