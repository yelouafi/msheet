import {expect} from "bun:test";
import {cellMenu} from "./workbook-context-menu-behavior";
import {openPivotBrowser, plainPivotValue as plain} from "./workbook-pivot-browser";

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

export const pivotFormattingScenarios = [
  ["shows PivotTable source details from the grid menu in a real browser", exercisePivotShowDetails],
] as const;
