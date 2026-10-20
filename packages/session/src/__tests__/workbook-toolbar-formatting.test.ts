import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookToolbarFormattingReadModel, getWorkbookNumberFormatPreviewReadModel } from "../workbook-toolbar-formatting";
import { buildCurrencyDisplayFormat } from "@msheet/formula/display-format";

it("previews literal whitespace and restores exact format source through undo and redo", async () => {
  const session = createWorkbookSession({settings: {locale: 'en-US'}}, () => {});
  try {
    await session.pasteText('=-296.49');
    const before = session.snapshot(), pattern = '#,##0.00_ ;[Red]\\-#,##0.00\\ ';
    expect(getWorkbookNumberFormatPreviewReadModel(before, pattern).display).toEqual({text: '-296.49 ', color: '#ff0000'});
    expect(session.snapshot()).toBe(before);
    expect((await session.formatSelection({displayFormat: pattern})).status).toBe('committed');
    const formatted = session.snapshot().workbook.document();
    expect(session.snapshot().workbook.cell('sheet-1', {row: 0, col: 0})?.format?.displayFormat).toBe(pattern);
    await session.execute({kind: 'session.stepDecimalPlaces', delta: 1});
    const increased = getWorkbookToolbarFormattingReadModel(session.snapshot()).currentDisplayFormat;
    expect(getWorkbookNumberFormatPreviewReadModel(session.snapshot(), increased!).display).toEqual({text: '-296.490 ', color: '#ff0000'});
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(formatted);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(formatted);
    expect(getWorkbookNumberFormatPreviewReadModel(session.snapshot(), pattern).display).toEqual({text: '-296.49 ', color: '#ff0000'});
  } finally {session.dispose();}
});

it("steps font sizes in queue order over merged selections and clamps at both limits", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute({kind: "cells.merge", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"});
  session.select("sheet-1", {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]});
  const before = session.snapshot().workbook.document(), step = getWorkbookToolbarFormattingReadModel(session.snapshot()).fontSizeSteps[1].command;
  await Promise.all([session.execute(step), session.execute(step)]);
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).currentFontSize).toBe(15);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})).toBeUndefined();
  await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  for (const [fontSize, delta] of [[6, -1], [72, 1]] as const) {
    await session.formatSelection({fontSize}); const atLimit = session.snapshot().workbook.document();
    expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).fontSizeSteps.find(item => item.delta === delta)?.enabled).toBe(false);
    await session.execute({kind: "session.stepFontSize", delta}); expect(session.snapshot().workbook.document()).toEqual(atLimit);
  }
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: false}}});
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).fontSizeSteps).toHaveLength(2);
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).fontSizeSteps.every(item => !item.enabled)).toBe(true);
  expect((await session.execute({kind: "session.stepFontSize", delta: -1})).status).toBe("rejected"); session.dispose();
});

it("derives owned formatting controls and dispatches relative commands in queue order", async () => {
  const session = createWorkbookSession({settings: {locale: "fr-FR"}}, () => {});
  const before = getWorkbookToolbarFormattingReadModel(session.snapshot());
  expect(before).toMatchObject({activeCellLabel: "A1", resolvedCurrencySymbol: "€", currentWrapStyle: "overflow", enabled: true});
  expect(Object.isFrozen(before.textStyles[0].command)).toBe(true);
  expect(before.numberFormatSettings).toMatchObject({locale: "fr-FR", currencySymbol: "€", decimalSeparator: ","});
  expect(Object.isFrozen(before.numberFormatSettings)).toBe(true);
  const bold = before.textStyles[0].command;
  const first = session.execute(bold), second = session.execute(bold);
  expect((await first).status).toBe("committed");
  expect((await second).status).toBe("committed");
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).textStyles[0].active).toBe(false);
  await session.undo();
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).textStyles[0].active).toBe(true);
  expect(before.textStyles[0].active).toBe(false);
  const currency = before.displayFormatShortcuts[0].command;
  expect((await session.execute(currency)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.displayFormat).toBe(buildCurrencyDisplayFormat("€"));
  const increase = before.displayFormatShortcuts[3].command;
  const a = session.execute(increase), b = session.execute(increase);
  await a; await b;
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.displayFormat).toContain("0.0000");
  session.beginEdit("draft");
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).enabled).toBe(false);
  session.dispose();
});

it("exposes alignment and wrapping commands and follows protection from the captured version", async () => {
  const session = createWorkbookSession({}, () => {});
  const before = getWorkbookToolbarFormattingReadModel(session.snapshot());
  expect((await session.execute(before.horizontalAligns[1].command)).status).toBe("committed");
  expect((await session.execute(before.verticalAligns[2].command)).status).toBe("committed");
  expect((await session.execute(before.wrapStyles[1].command)).status).toBe("committed");
  const formatted = getWorkbookToolbarFormattingReadModel(session.snapshot());
  expect(formatted.activeCellFormat).toMatchObject({align: "center", verticalAlign: "bottom", wrapStyle: "wrap"});
  expect(formatted.horizontalAligns[1].active).toBe(true);
  expect(formatted.verticalAligns[2].active).toBe(true);
  expect(formatted.wrapStyles[1].active).toBe(true);
  expect(before.currentWrapStyle).toBe("overflow");
  expect((await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}})).status).toBe("committed");
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).textStyles).toHaveLength(4);
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).textStyles.every(option => !option.enabled)).toBe(true);
  expect(formatted.enabled).toBe(true);
  expect(await session.execute(formatted.textStyles[0].command)).toMatchObject({status: "rejected", code: "worksheetProtected"});
  session.dispose();
});

it("reads and toggles the merged anchor when the selected cell is covered", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.merge", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"});
  await session.formatSelection({bold: true, displayFormat: "0.00"});
  session.select("sheet-1", {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]});
  const model = getWorkbookToolbarFormattingReadModel(session.snapshot());
  expect(model.textStyles[0].active).toBe(true);
  expect((await session.execute(model.textStyles[0].command)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.bold).toBe(false);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})).toBeUndefined();
  expect((await session.execute(model.displayFormatShortcuts[3].command)).status).toBe("committed");
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).currentDisplayFormat).toBe("0.000");
  expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 1});
  session.dispose();
});

it("previews sample, merged formula values and errors without changing the captured document", async () => {
  const {getWorkbookNumberFormatPreviewReadModel: preview} = await import('../workbook-toolbar-formatting');
  const session = createWorkbookSession({settings: {locale: 'en-US'}}, () => {});
  expect(preview(session.snapshot(), '0.00')).toMatchObject({sourceLabel: undefined, input: '1234.56', display: {text: '1234.56'}});
  await session.pasteText('=100/4');
  await session.execute({kind: 'cells.merge', sheetId: 'sheet-1', range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: 'all', coveredContent: 'reject'});
  session.goTo('B2');
  const before = session.snapshot();
  expect(preview(before, '0.00%')).toMatchObject({sourceLabel: 'A1', input: '=100/4', display: {text: '2500.00%'}});
  expect(preview(before, '')).toMatchObject({display: {text: '25'}});
  expect(session.snapshot()).toBe(before);
  session.goTo('C1'); await session.pasteText('=1/0');
  expect(preview(session.snapshot(), '0.00')).toMatchObject({sourceLabel: 'C1', display: {text: '#DIV/0!'}});
  expect(preview(before, '0.00')).toMatchObject({sourceLabel: 'A1', display: {text: '25.00'}});
  session.dispose();
});
