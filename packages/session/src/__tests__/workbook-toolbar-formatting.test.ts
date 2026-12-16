import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { createWorkbookSession, loadWorkbookSession } from "../workbook-session";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
import { getWorkbookToolbarFormattingReadModel, getWorkbookNumberFormatPreviewReadModel } from "../workbook-toolbar-formatting";
import { buildCurrencyDisplayFormat } from "@msheet/formula/display-format";

it("previews inherited source font0 without authoring an explicit override", async () => {
  const seed = createWorkbookSession({}, () => {});
  const loaded = loadWorkbookSession({...seed.snapshot().workbook.document(),
    defaultTextColor: {kind: "theme", slot: "dk1", tint: 0.5},
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#404040"}}}, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session, before = session.snapshot();
  expect(getWorkbookToolbarFormattingReadModel(before).colors.textColor).toBe("#9f9f9f");
  expect(session.snapshot()).toBe(before);
  expect(before.workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  await session.formatSelection({textColor: "#9f9f9f"});
  await session.formatSelection({textColor: null});
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).colors.textColor).toBe("#9f9f9f");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.textColor).toBeUndefined();
  session.dispose(); seed.dispose();
});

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

it("keeps theme and RGB twins distinct, arbitrary tints exact and previews current", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: OFFICE_COLOR_THEME,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#404040"}}});
  await session.formatSelection({textColor: {kind: "theme", slot: "dk1", tint: 0.123456789}, bgColor: {kind: "theme", slot: "dk1"}});
  const model = getWorkbookToolbarFormattingReadModel(session.snapshot());
  expect(model.colorPickers.textColor.spec).toEqual({kind: "theme", slot: "dk1", tint: 0.123456789});
  expect(model.colorPickers.textColor.explicit).toBe(true);
  expect(model.colorPickers.textColor.preview).toBe("#575757");
  expect(model.colorPickers.textColor.options).toHaveLength(96);
  expect(model.colorPickers.textColor.options.filter(item => item.active)).toEqual([]);
  expect(model.colorPickers.bgColor.options.filter(item => item.active).map(item => item.key)).toEqual(["theme:dk1:0"]);
  expect(model.colorPickers.bgColor.rgbSelection).toBeUndefined();
  await session.formatSelection({bgColor: "#404040"});
  const rgb = getWorkbookToolbarFormattingReadModel(session.snapshot());
  expect(rgb.colorPickers.bgColor.rgbSelection).toBe("#404040");
  expect(rgb.colorPickers.bgColor.options.filter(item => item.active)).toEqual([]);
  expect(rgb.colors.bgColor).toBe("#404040");
  await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: session.snapshot().workbook.colorTheme,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#808080"}}});
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).colors.bgColor).toBe("#404040");
  expect(model.colors.bgColor).toBe("#404040");
  session.dispose();
});

it.each(["manual", "formula"] as const)("shows implicit %s hyperlink blue, explicit raw overrides and palette-aware tint without authoring defaults", async kind => {
  const {FORMULA_FUNCTION_PACKS} = await import("@msheet/formula-packs-full-preset");
  const session = createWorkbookSession({formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: OFFICE_COLOR_THEME,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#cc0000"}}});
  await session.pasteText(kind === "formula" ? '=HYPERLINK("https://example.test","Link")' : "Link");
  if (kind === "manual") await session.execute({kind: "cells.annotate", sheetId: "sheet-1", writes: [{row: 0, col: 0, hyperlink: {kind: "external", target: "https://example.test"}}]});
  const before = session.snapshot();
  expect(getWorkbookToolbarFormattingReadModel(before).colorPickers.textColor).toMatchObject({source: "hyperlink", spec: "#0563c1", preview: "#0563c1", explicit: false, rgbSelection: "#0563c1"});
  expect(before.workbook.cell("sheet-1", {row: 0, col: 0})?.format?.textColor).toBeUndefined();
  expect(session.snapshot()).toBe(before);
  for (const spec of [{kind: "theme", slot: "dk1"} as const, "#cc0000", {kind: "theme", slot: "dk1", tint: 0.5} as const]) {
    await session.formatSelection({textColor: spec});
    const model = getWorkbookToolbarFormattingReadModel(session.snapshot()).colorPickers.textColor;
    expect(model.spec).toEqual(spec); expect(model.explicit).toBe(true);
  }
  const authored = session.snapshot().workbook.document().sheets;
  await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: session.snapshot().workbook.colorTheme,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#404040"}}});
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).colorPickers.textColor.preview).toBe("#9f9f9f");
  expect(session.snapshot().workbook.document().sheets).toEqual(authored);
  await session.formatSelection({textColor: null});
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).colorPickers.textColor).toMatchObject({spec: "#0563c1", preview: "#0563c1", explicit: false});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.textColor).toBeUndefined();
  session.dispose();
});

it("shows old-native absent font0 as implicit concrete black while preserving raw absence and ignoring conditional presentation", async () => {
  const seed = createWorkbookSession({}, () => {}), {defaultTextColor: _default, ...document} = seed.snapshot().workbook.document();
  const loaded = loadWorkbookSession(document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session, before = session.snapshot();
  expect(getWorkbookToolbarFormattingReadModel(before).colorPickers.textColor).toMatchObject({spec: "#000000", preview: "#000000", explicit: false});
  expect(getWorkbookToolbarFormattingReadModel(before).colorPickers.bgColor.spec).toBeUndefined();
  expect(session.snapshot()).toBe(before);
  await session.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {type: "formula", formula: "=TRUE"}, format: {textColor: "#ff0000"}}});
  expect(session.snapshot().workbook.format("sheet-1", {row: 0, col: 0}).format?.textColor).toEqual({hex: "#ff0000"});
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).colorPickers.textColor).toMatchObject({spec: "#000000", preview: "#000000", explicit: false});
  await session.formatSelection({textColor: "#000000"});
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).colorPickers.textColor.explicit).toBe(true);
  await session.formatSelection({textColor: null});
  expect(session.snapshot().workbook.document().defaultTextColor).toBeUndefined();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.format?.textColor).toBeUndefined();
  expect(getWorkbookToolbarFormattingReadModel(session.snapshot()).colorPickers.textColor).toMatchObject({spec: "#000000", preview: "#000000", explicit: false});
  seed.dispose(); session.dispose();
});

it("steps the authored accounting format and restores exact tokens through undo", async () => {
  const session = createWorkbookSession({settings: {locale: "en-US"}}, error => {throw error;});
  try {
    await session.pasteText("1234.5");
    const original = String.raw`_-* #,##0.00\ _F_-;\-* #,##0.00\ _F_-;_-* "-"??\ _F_-;_-@_-`;
    expect((await session.formatSelection({displayFormat: original})).status).toBe("committed");
    const before = session.snapshot();
    expect((await session.execute({kind: "session.stepDecimalPlaces", delta: 1})).status).toBe("committed");
    expect(session.snapshot().workbook.authoredFormat("sheet-1", {row: 0, col: 0})?.displayFormat)
      .toBe(String.raw`_-* #,##0.000\ _F_-;\-* #,##0.000\ _F_-;_-* "-"???\ _F_-;_-@_-`);
    const increased = session.snapshot();
    expect((await session.execute({kind: "session.stepDecimalPlaces", delta: -1})).status).toBe("committed");
    expect(session.snapshot().workbook.authoredFormat("sheet-1", {row: 0, col: 0})?.displayFormat).toBe(original);
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(increased.workbook.document());
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().workbook.authoredFormat("sheet-1", {row: 0, col: 0})?.displayFormat).toBe(original);
    expect(before.workbook.authoredFormat("sheet-1", {row: 0, col: 0})?.displayFormat).toBe(original);
  } finally {session.dispose();}
});
