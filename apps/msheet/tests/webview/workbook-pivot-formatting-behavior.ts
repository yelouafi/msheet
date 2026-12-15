import {exercisePivotComprehensive} from "./workbook-pivot-comprehensive-behavior";
import {expect} from "bun:test";
import {cellMenu, clickWorkbookCell} from "./workbook-context-menu-behavior";
import {dragPivotField, openPivotBrowser, plainPivotValue as plain} from "./workbook-pivot-browser";

export async function exercisePivotShowDetails(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin);
  await ui.paste("Region\tSales\nEast\t10\nWest\t20");
  await ui.goTo("A1:B3"); await ui.create();
  const before = await ui.document(), report = Object.values(before.pivotTables)[0]!;
  await ui.goTo("B4"); await cellMenu(view, 3, 1);
  const item = '[data-testid="workbook-context-pivot.showDetails"]';
  await ui.wait(`!!document.querySelector('${item}') && !document.querySelector('${item}').disabled`);
  await view.evaluate(`document.querySelector('${item}').scrollIntoView({block: 'center'})`);
  await view.click(item); await ui.wait(`!document.querySelector('[data-testid="workbook-context-menu"]')`);
  const after = await ui.document(), detailsId = after.sheetOrder.find(id => !before.sheetOrder.includes(id))!;
  expect(after.sheetOrder).toHaveLength(3); expect(detailsId).toBeDefined(); expect(detailsId).not.toBe(report.sheetId);
  expect(after.pivotTables).toEqual(before.pivotTables);
  expect(await ui.read(snapshot => ({
    rows: [0, 1, 2].map(row => [0, 1].map(col => plain(snapshot.cell(detailsId, {row, col})?.value))),
    bold: [0, 1].map(col => snapshot.cell(detailsId, {row: 0, col})?.format?.bold),
  }))).toEqual({rows: [["Region", "Sales"], ["East", 10], ["West", 20]], bold: [true, true]});
  await ui.goTo("B2"); await ui.value("10");
  await ui.history(before, after); await ui.goTo("B3"); await ui.value("20");
  await ui.reload(); await ui.goTo("A1"); await ui.value("Region");
}

export async function exercisePivotMeasureFormat(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin);
  await ui.paste("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30"); await ui.goTo("A1:C3"); await ui.create();
  const before = await ui.document(), report = Object.values(before.pivotTables)[0]!, measure = report.definition.measures[1]!;
  const root = `[data-testid="workbook-pivot-measure-${measure.id}"]`;
  await ui.valueSettings(measure.id);
  const picker = `[data-testid="workbook-pivot-measure-format-${measure.id}"]`;
  await view.evaluate(`document.querySelector('${picker}').scrollIntoView({block: 'center'})`); await view.click(picker);
  await ui.wait(`!!document.querySelector('[role="menu"][aria-label="Number format options"]')`);
  await view.evaluate(`Array.from(document.querySelectorAll('[role="menu"][aria-label="Number format options"] button')).find(button => button.querySelector('span.min-w-0')?.textContent.trim() === 'Currency').click()`);
  // The picker applies live (one command, one history entry); there is no Apply.
  await ui.saved();
  await ui.wait(`document.querySelector('${picker}')?.getAttribute('aria-label')?.includes('Currency')`);
  const after = await ui.document();
  expect(after.pivotTables[report.id]!.definition.measures[1]).toMatchObject({id: measure.id, displayFormat: "$#,##0.00"});
  expect(after.pivotTables[report.id]!.definition.measures[0]).toEqual(report.definition.measures[0]);
  const cells = after.results.pivots[report.id]!.layout.cells.filter(cell => cell.measureId === measure.id &&
    ["value", "columnGrandTotal", "rowGrandTotal", "grandTotal", "subtotal"].includes(cell.role));
  expect(cells).toHaveLength(3);
  expect(await ui.read(snapshot => cells.map(cell => snapshot.format(report.sheetId,
    {row: report.anchor.row + cell.offset.row, col: report.anchor.col + cell.offset.col}).format?.displayFormat)))
    .toEqual(["$#,##0.00", "$#,##0.00", "$#,##0.00"]);
  await ui.history(before, after); await ui.reload();
}

export async function exercisePivotCopyValues(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin);
  await ui.paste("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30"); await ui.goTo("A1:C3"); await ui.create();
  const initial = await ui.document(), report = Object.values(initial.pivotTables)[0]!, measure = report.definition.measures[1]!;
  const root = `[data-testid="workbook-pivot-measure-${measure.id}"]`;
  await ui.valueSettings(measure.id);
  await ui.customFormat(measure.id, "0.00"); await ui.saved();
  const before = await ui.document();
  expect(before.pivotTables[report.id]!.definition.measures[1]!.displayFormat).toBe("0.00");
  await ui.goTo("A1:C4");
  const text = await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'), data = new DataTransfer();
    grid.focus(); grid.dispatchEvent(new ClipboardEvent('copy', {bubbles: true, cancelable: true, clipboardData: data}));
    window.__pivotCopyData = data; return data.getData('text/plain');})()`);
  expect(text).toBe("Region\tSum of Units\tSum of Sales\nEast\t2\t20.00\nWest\t3\t30.00\nGrand Total\t5\t50.00");
  await ui.goTo("F1");
  await view.evaluate(`(() => {const grid = document.querySelector('${ui.grid}'); grid.focus();
    grid.dispatchEvent(new ClipboardEvent('paste', {bubbles: true, cancelable: true, clipboardData: window.__pivotCopyData}));})()`);
  await ui.saved(); const after = await ui.document();
  expect(after.pivotTables).toEqual(before.pivotTables);
  expect(await ui.read(snapshot => ({
    header: snapshot.cell(report.sheetId, {row: 0, col: 5}),
    value: snapshot.cell(report.sheetId, {row: 1, col: 7}),
  }))).toMatchObject({header: {input: "Region", value: "Region"},
    value: {input: "20", value: {kind: "number", value: 20}, format: {displayFormat: "0.00"}}});
  await ui.history(before, after); await ui.reload();
  await ui.goTo("H2"); await ui.paste("99"); await ui.value("99");
  expect(await ui.read(snapshot => plain(snapshot.cell(report.sheetId, {row: 1, col: 2})?.value))).toBe(20);
}

export async function exercisePivotStyles(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin);
  await ui.paste("Region\tQuarter\tUnits\tSales\nEast\tQ1\t2\t20\nEast\tQ2\t4\t40\nNorth\tQ1\t3\t30\nSouth\tQ1\t5\t50\nWest\tQ2\t6\t60");
  await ui.goTo("A1:D6"); await ui.create(); const before = await ui.document(), report = Object.values(before.pivotTables)[0]!;
  await ui.section('[data-testid="workbook-pivot-presentation"]');
  await ui.select('[data-testid="workbook-pivot-style"]', "mediumGreen");
  const styled = await ui.document(); await ui.history(before, styled);
  await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-pivot-presentation"] label')).find(label => label.textContent.trim() === 'Banded columns').querySelector('input').click()`);
  await ui.saved(); const after = await ui.document();
  expect(after.pivotTables[report.id]!.definition.style).toEqual({styleId: "mediumGreen", showRowHeaders: true, showColumnHeaders: true, bandedRows: true, bandedColumns: true});
  expect(await ui.read(snapshot => snapshot.pivotCellStyles(report.sheetId, {start: {row: 0, col: 2}, end: {row: 1, col: 2}}).map(entry => entry.pivotTableStyle)))
    .toMatchObject([{styleId: "mediumGreen", role: "measureHeader", bodyRowIndex: -1},
      {role: "value", bodyRowIndex: 0, dataColumnIndex: 0, bandedRows: true, bandedColumns: true}]);
  expect(await view.evaluate(`document.querySelector('[data-testid="workbook-pivot-style"]').value`)).toBe("mediumGreen");
  await ui.history(styled, after);
  await ui.select('[data-testid="workbook-pivot-style"]', "none");
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-pivot-presentation"] input[type="checkbox"]')).every(input => input.disabled)`)).toBe(true);
  expect((await ui.document()).pivotTables[report.id]!.definition.style.bandedColumns).toBe(true);
  await ui.button("Undo"); await ui.saved(); expect(await ui.document()).toEqual(after);
  expect(await view.evaluate(`Array.from(document.querySelectorAll('[data-testid="workbook-pivot-presentation"] label')).find(label => label.textContent.trim() === 'Banded columns').querySelector('input').disabled`)).toBe(false);
  await ui.reload();
}

export async function exercisePivotEmptyItems(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin);
  await ui.paste("Region\tChannel\tSales\nEast\tOnline\t10\nWest\tRetail\t20\nNorth\tOnline\t30");
  await ui.goTo("A1:C4"); await ui.create(); await ui.move("Channel", "filters");
  const initial = await ui.document(), report = Object.values(initial.pivotTables)[0]!, region = report.definition.rowFieldIds[0]!, filter = report.definition.filters[0]!;
  // The report filter is edited in its grid menu, opened from the field list link.
  await ui.button("Filter Channel in the grid", '[data-testid="workbook-pivot-area-filters"]');
  const filterRoot = '[data-testid="pivot-table-filter-menu"]';
  await ui.wait(`!!document.querySelector('${filterRoot} input[aria-label="Retail"]')`);
  await view.click(`${filterRoot} input[aria-label="Retail"]`); await view.click('[data-testid="pivot-table-filter-apply"]');
  await ui.wait(`!document.querySelector('${filterRoot}') && document.querySelector('[data-testid="pivot-table-filter-anchor-${filter.id}"]')?.dataset.filterActive === 'true'`);
  await ui.saved();
  const before = await ui.document();
  expect(before.results.pivots[report.id]!.result.rowTree.map(node => node.displayValue)).toEqual(["East", "North"]);
  const axis = `[data-testid="workbook-pivot-axis-presentation-${region}"]`;
  await ui.section(axis);
  await ui.wait(`!!document.querySelector('${axis} input[type="checkbox"]')`);
  await view.evaluate(`document.querySelector('${axis} input[type="checkbox"]').scrollIntoView({block: 'center'})`); await view.click(`${axis} input[type="checkbox"]`);
  await ui.saved(); const after = await ui.document();
  expect(after.pivotTables[report.id]!.definition.showItemsWithNoDataFieldIds).toEqual([region]);
  expect(await view.evaluate(`document.querySelector('${axis} input[type="checkbox"]').checked`)).toBe(true);
  expect(await ui.read(snapshot => ({end: snapshot.pivotReports()[0]!.range!.end,
    rows: [1, 2, 3, 4].map(row => [0, 1].map(col => plain(snapshot.cell(report.sheetId, {row, col})?.value)))})))
    .toEqual({end: {row: 4, col: 1}, rows: [["East", 10], ["West", null], ["North", 30], ["Grand Total", 40]]});
  const west = after.results.pivots[report.id]!.result.cells.find(cell => cell.role === "value" && cell.coordinates.row.at(-1)?.value === "West")!;
  expect(west).toMatchObject({value: null, sourceRecordCount: 0});
  expect(west.coordinates.row.map(member => member.value)).toEqual(["West"]);
  await ui.history(before, after); await ui.reload();
}

export async function exerciseConditionalIconSets(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin); await ui.paste("0\t67\n50\t\n100\t"); await ui.goTo("A1:A3");
  await ui.button("Conditional formatting"); await ui.button("New rule");
  await view.click('[data-testid="conditional-format-rule-family-select"]'); await ui.button("Visual", '[data-testid="conditional-format-rule-family-menu"]');
  await view.click('[data-testid="conditional-format-rule-option-select"]'); await ui.button("Icon set", '[data-testid="conditional-format-rule-option-menu"]');
  // The previous dropdown restores its trigger on the next animation frame.
  // Wait for that handoff before moving focus into the icon-set keyboard menu.
  await view.evaluate(`new Promise(resolve => requestAnimationFrame(() => resolve(true)))`);
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "conditional-format-rule-option-select");
  const picker = '[data-testid="conditional-format-icon-set-select"]', menu = '[data-testid="conditional-format-icon-set-menu"]';
  await ui.wait(`!!document.querySelector('${picker}')`); await view.evaluate(`document.querySelector('${picker}').focus()`); await ui.key("ArrowDown");
  const focused = (id: string) => ui.wait(`document.activeElement?.getAttribute('data-testid')`, `conditional-format-icon-set-option-${id}`);
  await focused("3Arrows"); await ui.key("ArrowDown"); await focused("3ArrowsGray");
  await ui.key("End"); await focused("3TrafficLights2"); await ui.key("Home"); await ui.key("t"); await ui.key("r"); await focused("3TrafficLights1");
  await ui.key("Escape"); await ui.wait(`!document.querySelector('${menu}')`);
  await ui.wait(`document.activeElement === document.querySelector('${picker}')`);
  await ui.key("ArrowDown"); await focused("3Arrows"); await ui.key("Enter");
  await view.click('[data-testid="conditional-format-icon-set-reverse"]'); await view.click('[data-testid="conditional-format-icon-set-show-icon-only"]');
  // The rule form scrolls inside the panel: bring the stop's picker into view before clicking it.
  await view.evaluate(`document.querySelector('[data-testid="conditional-format-max-stop-reference"]').scrollIntoView({block: 'nearest'})`);
  await view.click('[data-testid="conditional-format-max-stop-reference"]'); await clickWorkbookCell(view, 0, 1);
  await ui.wait(`document.querySelector('[data-testid="conditional-format-max-stop-value"]').value`, "=B1");
  expect(await view.evaluate(`document.querySelector('select[aria-label="High threshold type"]').value`)).toBe("percent");
  const before = await ui.document(); await ui.button("Add rule"); await ui.saved(); const after = await ui.document(), sheetId = after.sheetOrder[0]!;
  expect(await ui.read(snapshot => [0, 2].map(row => snapshot.format(sheetId, {row, col: 0}).format?.iconSet)))
    .toEqual([{iconSet: "3Arrows", iconIndex: 2, showValue: false}, {iconSet: "3Arrows", iconIndex: 0, showValue: false}]);
  await ui.history(before, after); await ui.reload();
}

export async function exercisePivotFieldMenuKeyboard(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin); await ui.paste("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30");
  await ui.goTo("A1:C3"); await ui.create(); const before = await ui.document();
  const trigger = '[data-testid="pivot-table-field-header-anchor-0-0"]', menu = '[data-testid="pivot-table-grid-field-menu"]';
  await ui.wait(`!!document.querySelector('${trigger}')`);
  const triggerId = await view.evaluate(`document.querySelector('${trigger}').id`); expect(triggerId).toBeTruthy();
  await view.click(trigger); await ui.wait(`!!document.activeElement?.closest('${menu}')`);
  await view.evaluate(`document.querySelector('[data-testid="pivot-table-grid-filter-cancel"]').focus()`); await ui.key("Tab");
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "pivot-table-grid-sort-ascending");
  await view.evaluate(`document.activeElement.dispatchEvent(new KeyboardEvent('keydown', {key: 'Tab', shiftKey: true, bubbles: true, cancelable: true}))`);
  await ui.wait(`document.activeElement?.getAttribute('data-testid')`, "pivot-table-grid-filter-cancel");
  await ui.key("Escape"); await ui.wait(`!document.querySelector('${menu}')`);
  await ui.wait(`document.activeElement === document.querySelector('${trigger}')`);
  expect(await view.evaluate(`document.querySelector('${trigger}').id`)).toBe(triggerId); expect(await ui.document()).toEqual(before);
  await view.click(trigger); await view.click('[data-testid="pivot-table-grid-sort-descending"]'); await ui.saved();
  const sorted = await ui.document(), report = Object.values(sorted.pivotTables)[0]!;
  expect(sorted.results.pivots[report.id]!.result.rowTree.map(node => node.displayValue)).toEqual(["West", "East"]);
  await ui.history(before, sorted);
  await view.click(trigger); await view.click(`${menu} input[aria-label="West"]`);
  expect(await ui.document()).toEqual(sorted); await view.click('[data-testid="pivot-table-grid-filter-cancel"]');
  expect(await ui.document()).toEqual(sorted);
  await view.click(trigger); await view.click(`${menu} input[aria-label="West"]`); await view.click('[data-testid="pivot-table-grid-filter-apply"]');
  await ui.saved(); const filtered = await ui.document();
  expect(filtered.results.pivots[report.id]!.result.rowTree.map(node => node.displayValue)).toEqual(["East"]);
  expect(await view.evaluate(`document.querySelector('${trigger}').getAttribute('data-filter-active')`)).toBe("true");
  await ui.history(sorted, filtered); await ui.reload();
  const clear = async () => {await view.click(trigger); await view.click('[data-testid="pivot-table-grid-clear-filter"]'); await ui.saved();};
  await clear();
  for (const [kind, option, value, expected] of [["label", "beginsWith", "W", "West"], ["value", "greaterThan", "2", "West"], ["rank", "top10", "1", "West"]] as const) {
    const prior = await ui.document(); await view.click(trigger);
    await ui.select(`[data-testid="pivot-table-grid-${kind === "label" ? "label" : "value"}-filter"]`, option);
    const dialog = `[data-testid="pivot-table-${kind}-filter-dialog"]`;
    await ui.wait(`!!document.querySelector('${dialog}')`);
    await ui.wait(`document.activeElement?.getAttribute('data-testid')`, `pivot-table-${kind}-filter-${kind === "rank" ? "count" : "value"}`);
    await ui.input(`[data-testid="pivot-table-${kind}-filter-${kind === "rank" ? "count" : "value"}"]`, value);
    await view.click(`[data-testid="pivot-table-${kind}-filter-apply"]`); await ui.wait(`!document.querySelector('${dialog}')`); await ui.saved();
    const applied = await ui.document();
    expect(applied.results.pivots[report.id]!.result.rowTree.map(node => node.displayValue)).toEqual([expected]);
    expect(applied.pivotTables[report.id]!.definition.filters).toMatchObject([{kind, fieldId: report.definition.rowFieldIds[0]}]);
    await view.click(trigger);
    expect(await view.evaluate(`document.querySelector('${menu}').getAttribute('role')`)).toBe('dialog');
    expect(await view.evaluate(`document.querySelector('[data-testid="pivot-table-grid-${kind}-filter-summary"]').textContent.trim()`))
      .toBe(kind === 'label' ? 'Label: Begins with “W”' : kind === 'value' ? 'Value: Sum of Units · Greater than 2' : 'Rank: Top 1 items · Sum of Units');
    await ui.key('Escape');
    await ui.history(prior, applied); await clear();
  }
  await ui.reload();
}


export async function exercisePivotFieldDragging(view: Bun.WebView, origin: string) {
  const ui = await openPivotBrowser(view, origin);
  await ui.paste("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30"); await ui.goTo("A1:C3"); await ui.create();
  const original = await ui.document(), report = Object.values(original.pivotTables)[0]!, region = report.definition.rowFieldIds[0];
  const drag = (sourceId: string, area: string, cancel = false) => dragPivotField(view, ui, sourceId, area, cancel);
  expect(await view.evaluate(`(() => {const rect = document.querySelector('[data-testid="pivot-drag-item-${region}"]').getBoundingClientRect(); return rect.width >= 24 && rect.height >= 24})()`)).toBe(true);
  // A short window makes the panel scroll: start at its top and drag to its bottom edge.
  await view.resize(1440, 640); await Bun.sleep(100);
  const scrollStart = await view.evaluate(`(() => {
    const source = document.querySelector('[data-testid="pivot-drag-item-${region}"]'); source.scrollIntoView({block: 'nearest'}); document.querySelector('[data-testid="workbook-pivot-panel"] fieldset').scrollTop = 0;
    const sourceRect = source.getBoundingClientRect(), scroller = document.querySelector('[data-testid="workbook-pivot-panel"] fieldset'), rect = scroller.getBoundingClientRect();
    source.dispatchEvent(new PointerEvent('pointerdown', {bubbles: true, cancelable: true, pointerId: 84, isPrimary: true, button: 0, buttons: 1, clientX: sourceRect.left + 8, clientY: sourceRect.top + 8}));
    window.dispatchEvent(new PointerEvent('pointermove', {bubbles: true, cancelable: true, pointerId: 84, isPrimary: true, button: 0, buttons: 1, clientX: rect.left + 16, clientY: rect.bottom - 8}));
    return scroller.scrollTop;
  })()`);
  await ui.wait(`document.querySelector('[data-testid="workbook-pivot-panel"] fieldset').scrollTop > ${scrollStart}`);
  await view.evaluate(`window.dispatchEvent(new KeyboardEvent('keydown', {key: 'Escape', bubbles: true, cancelable: true}))`);
  expect(await ui.document()).toEqual(original);
  await drag(`pivot-drag-item-${region}`, "columns", true); expect(await ui.document()).toEqual(original);
  await drag(`pivot-drag-item-${region}`, "columns");
  const moved = await ui.document(); expect(moved.pivotTables[report.id]!.definition).toMatchObject({rowFieldIds: [], columnFieldIds: [region]});
  await ui.history(original, moved);
  await drag(`pivot-drag-field-${region}`, "filters");
  const filtered = await ui.document(); expect(filtered.pivotTables[report.id]!.definition).toMatchObject({columnFieldIds: [region], filters: [{kind: "items", fieldId: region, mode: "exclude", items: []}]});
  await ui.history(moved, filtered);
  const sales = report.definition.measures[1].id;
  await drag(`pivot-drag-item-${sales}`, "values");
  const reordered = await ui.document();
  expect(reordered.pivotTables[report.id]!.definition.measures.map(measure => measure.id)).toEqual([sales, report.definition.measures[0].id]);
  await ui.history(filtered, reordered); await ui.reload();
}

export const pivotFormattingScenarios = [
  ["creates a PivotTable and exposes its field list in a real browser", exercisePivotComprehensive],
  ["drags PivotTable fields between areas with cancellation and exact history", exercisePivotFieldDragging],
  ["shows PivotTable source details from the grid menu in a real browser", exercisePivotShowDetails],
  ["formats a PivotTable measure through Value field settings in a real browser", exercisePivotMeasureFormat],
  ["copies displayed PivotTable results as ordinary values in a real browser", exercisePivotCopyValues],
  ["applies PivotTable style presets and banding in a real browser", exercisePivotStyles],
  ["shows filtered-out PivotTable items as blank rows in a real browser", exercisePivotEmptyItems],
  ["authors and evaluates conditional-format icon sets in a real browser", exerciseConditionalIconSets],
  ["keeps PivotTable field-menu keyboard focus contained and restores its trigger", exercisePivotFieldMenuKeyboard],
] as const;
