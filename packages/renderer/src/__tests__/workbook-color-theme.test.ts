import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession, getWorkbookPrintReadModel} from "@msheet/session";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {createSpreadsheetPrintPreviewViewModel} from "../print-preview-view-model";
const id = "sheet-1", at = {row: 0, col: 0}, viewport = {width: 600, height: 300, scrollLeft: 0, scrollTop: 0};
it("palette edits preserve implicit hyperlink presentation and update explicit hlink colors in grid and print", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId: id, writes: [
      {row: 0, col: 0, input: "Manual"},
      {row: 1, col: 0, input: '=HYPERLINK("https://example.test/formula","Formula")'},
      {row: 2, col: 0, input: "Explicit hlink"},
      {row: 3, col: 0, input: '=HYPERLINK("https://example.test/followed","Explicit folHlink")'},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.annotate", sheetId: id, writes: [
      {row: 0, col: 0, hyperlink: {kind: "external", target: "https://example.test/manual"}},
      {row: 2, col: 0, hyperlink: {kind: "external", target: "https://example.test/explicit"}},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId: id, writes: [
      {row: 2, col: 0, format: {textColor: {kind: "theme", slot: "hlink"}}},
      {row: 3, col: 0, format: {textColor: {kind: "theme", slot: "folHlink"}}},
    ]})).status).toBe("committed");
    const old = session.snapshot(), authored = old.workbook.document().sheets[id].cells;
    expect((await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: OFFICE_COLOR_THEME,
      colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, hlink: "#123456", folHlink: "#654321"}}})).status).toBe("committed");
    const next = session.snapshot();
    // Render the retained snapshot again after publication as well as the new one.
    for (const snapshot of [old, next]) {
      const document = snapshot.workbook.document(), cells = document.sheets[id].cells;
      expect(document.sheetOrder).toEqual(["sheet-1"]);
      expect(Object.hasOwn(document, "defaultTextColor")).toBe(true);
      expect(document.defaultTextColor).toEqual({kind: "theme", slot: "dk1"});
      expect(cells).toHaveLength(4);
      expect(cells).toEqual(authored);
      expect(cells.map(cell => [cell.row, cell.col, cell.data.format?.textColor])).toEqual([
        [0, 0, undefined], [1, 0, undefined],
        [2, 0, {kind: "theme", slot: "hlink"}], [3, 0, {kind: "theme", slot: "folHlink"}],
      ]);
      expect(cells.filter(cell => Object.hasOwn(cell.data.format ?? {}, "textColor"))).toHaveLength(2);
      expect(snapshot.workbook.cell(id, {row: 0, col: 0})?.hyperlink).toEqual({kind: "external", target: "https://example.test/manual"});
      expect(snapshot.workbook.cell(id, {row: 1, col: 0})).toMatchObject({value: "Formula", formulaHyperlinkTarget: "https://example.test/formula"});
      expect(snapshot.workbook.cell(id, {row: 3, col: 0})).toMatchObject({value: "Explicit folHlink", formulaHyperlinkTarget: "https://example.test/followed"});
      expect(snapshot.workbook.format(id, {row: 0, col: 0}).format?.textColor).toEqual({hex: "#0563c1"});
      expect(snapshot.workbook.format(id, {row: 1, col: 0}).format?.textColor).toEqual({hex: "#0563c1"});
      const grid = createWorkbookGridFrame(snapshot, viewport).frame.cellPanes.flatMap(pane => pane.cells).filter(cell => cell.displayValue !== "");
      expect(grid).toHaveLength(4);
      expect(grid.map(cell => [cell.bounds.topLeft.row, cell.bounds.topLeft.col, cell.displayValue, cell.textColor, cell.underline])).toEqual([
        [0, 0, "Manual", "#0563c1", true], [1, 0, "Formula", "#0563c1", true],
        [2, 0, "Explicit hlink", snapshot === old ? "#0563c1" : "#123456", true],
        [3, 0, "Explicit folHlink", snapshot === old ? "#954f72" : "#654321", true],
      ]);
      const print = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(snapshot), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
      expect(print.pages).toHaveLength(1);
      expect(print.pages[0].cells).toHaveLength(4);
      expect(print.pages[0].cells.map(cell => [cell.row, cell.col, cell.textColor])).toEqual([
        [0, 0, "#0563c1"], [1, 0, "#0563c1"],
        [2, 0, snapshot === old ? "#0563c1" : "#123456"], [3, 0, snapshot === old ? "#954f72" : "#654321"],
      ]);
    }
    expect(next.workbook.colorTheme.colors).toMatchObject({hlink: "#123456", folHlink: "#654321"});
    expect(old.workbook.colorTheme.colors).toMatchObject({hlink: "#0563c1", folHlink: "#954f72"});
  } finally {session.dispose();}
});
it("grid and print consume snapshot-resolved font fill and borders as concrete CSS with retained old colors", async () => {
  const initial = createWorkbookSession({rows: 5, cols: 5}, () => {});
  const loaded = loadWorkbookSession({...initial.snapshot().workbook.document(), colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#404040", lt2: "#c0c0c0", accent1: "#2468ac"}}}, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  await session.pasteText("Text");
  await session.formatSelection({textColor: {kind: "theme", slot: "dk1", tint: 0.5}, bgColor: {kind: "theme", slot: "lt2", tint: -0.5}});
  await session.execute({kind: "cells.borders", sheetId: id, writes: [{...at, side: "right", style: {color: {kind: "theme", slot: "accent1"}, width: 3, lineStyle: "double"}}]});
  const old = session.snapshot();
  const grid = createWorkbookGridFrame(old, viewport).frame;
  const cells = grid.cellPanes.flatMap(pane => pane.cells).filter(cell => cell.bounds.topLeft.row === 0 && cell.bounds.topLeft.col === 0);
  expect(cells).toHaveLength(1);
  expect(cells[0]).toMatchObject({textColor: "#9f9f9f", backgroundColor: "#606060"});
  const borders = grid.overlayCommandGroups.flat().filter(item => item.command.kind === "line" && item.command.color === "#2468ac");
  expect(borders).toHaveLength(1);
  expect(borders[0].command).toMatchObject({color: "#2468ac", lineStyle: "double", width: 3});
  const printed = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(old), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
  expect(printed.pages).toHaveLength(1);
  expect(printed.pages[0].cells).toHaveLength(1);
  expect(printed.pages[0].cells[0]).toMatchObject({textColor: "#9f9f9f", backgroundColor: "#606060"});
  expect(printed.pages[0].borders).toHaveLength(1);
  expect(printed.pages[0].borders[0]).toMatchObject({color: "#2468ac", lineStyle: "double"});
  await session.formatSelection({textColor: "#000000"});
  expect(createWorkbookGridFrame(old, viewport).frame.cellPanes[0].cells[0].textColor).toBe("#9f9f9f");
  expect(createWorkbookGridFrame(session.snapshot(), viewport).frame.cellPanes[0].cells[0].textColor).toBe("#000000");
  session.dispose(); initial.dispose();
});
it("inherited theme text stays below concrete Pivot headers and supplies ordinary grid print and editor defaults", async () => {
  const seed = createWorkbookSession({rows: 8, cols: 8}, () => {});
  const loaded = loadWorkbookSession({...seed.snapshot().workbook.document(), colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#404040"}}}, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  await session.execute({kind: "cells.write", sheetId: id, writes: [{...at, input: "Region"}, {row: 0, col: 1, input: "Sales"}, {row: 1, col: 0, input: "North"}, {row: 1, col: 1, input: "10"}]});
  await session.execute({kind: "pivot.create", name: "Report", sheetId: id, anchor: {row: 0, col: 4}, source: {kind: "range", sheetId: id, range: {start: at, end: {row: 1, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"}, definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "total", sourceFieldId: "sales", caption: "Total Sales", summarizeBy: "sum"}], style: {styleId: "mediumGreen", bandedRows: true, bandedColumns: false, showRowHeaders: true, showColumnHeaders: true}}});
  const frame = createWorkbookGridFrame(session.snapshot(), viewport).frame;
  const headers = frame.cellPanes.flatMap(pane => pane.cells).filter(cell => cell.bounds.topLeft.row === 0 && cell.bounds.topLeft.col === 5);
  const ordinary = frame.cellPanes.flatMap(pane => pane.cells).filter(cell => cell.bounds.topLeft.row === 1 && cell.bounds.topLeft.col === 1);
  expect(headers).toHaveLength(1); expect(ordinary).toHaveLength(1);
  expect(headers[0].textColor).toBe("#ffffff"); expect(ordinary[0].textColor).toBe("#404040");
  const printed = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(session.snapshot()), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
  expect(printed.pages).toHaveLength(1);
  const printHeaders = printed.pages[0].cells.filter(cell => cell.row === 0 && cell.col === 5);
  const printOrdinary = printed.pages[0].cells.filter(cell => cell.row === 1 && cell.col === 1);
  expect(printHeaders).toHaveLength(1); expect(printOrdinary).toHaveLength(1);
  expect(printHeaders[0].textColor).toBe("#ffffff"); expect(printOrdinary[0].textColor).toBe("#404040");
  session.selectCell(id, {row: 1, col: 1}); session.beginEdit();
  expect(createWorkbookGridFrame(session.snapshot(), viewport).editor?.textColor).toBe("#404040");
  session.dispose(); seed.dispose();
});

it.each([
  [0, "right", 0.5, "#9f9f9f"], [0, "right", -0.5, "#202020"],
  [1, "left", 0.5, "#9f9f9f"], [1, "left", -0.5, "#202020"],
] as const)("grid and print resolve border owner col=%s side=%s tint=%s to literal CSS", async (col, side, tint, expected) => {
  const seed = createWorkbookSession({rows: 5, cols: 5}, () => {});
  const loaded = loadWorkbookSession({...seed.snapshot().workbook.document(), colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#404040"}}}, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  await session.pasteText("Text");
  expect((await session.execute({kind: "cells.borders", sheetId: id, writes: [{row: 0, col, side, style: {color: {kind: "theme", slot: "dk1", tint}, width: 2, lineStyle: "dashed"}}]})).status).toBe("committed");
  const snapshot = session.snapshot(), grid = createWorkbookGridFrame(snapshot, viewport).frame;
  const lines = grid.overlayCommandGroups.flat().filter(item => item.command.kind === "line" && item.command.color === expected);
  expect(lines).toHaveLength(1);
  expect(lines[0].command).toMatchObject({color: expected, lineStyle: "dashed", width: 2});
  const printed = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(snapshot), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
  expect(printed.pages).toHaveLength(1);
  expect(printed.pages[0].borders).toHaveLength(1);
  expect(printed.pages[0].borders[0]).toMatchObject({color: expected, lineStyle: "dashed"});
  session.dispose(); seed.dispose();
});
it("palette Apply refreshes grid print borders and editor on active and inactive sheets without changing raw styles", async () => {
  const session = createWorkbookSession({rows: 6, cols: 6}, () => {});
  await session.execute({kind: "sheet.create", name: "Other"});
  for (const sheetId of [id, "sheet-2"]) {
    await session.execute({kind: "cells.write", sheetId, writes: [{...at, input: "Text"}]});
    await session.execute({kind: "cells.format", sheetId, writes: [{...at, format: {bgColor: {kind: "theme", slot: "accent1"}}}]});
    await session.execute({kind: "cells.borders", sheetId, writes: [{...at, side: "right", style: {color: {kind: "theme", slot: "accent1"}, width: 2, lineStyle: "dashed"}}]});
  }
  const old = session.snapshot();
  expect((await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: OFFICE_COLOR_THEME, colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#cc0000", accent1: "#00aa00"}}})).status).toBe("committed");
  const next = session.snapshot();
  expect(next.workbook.sheet(id).borderEdges).toBe(old.workbook.sheet(id).borderEdges);
  expect(next.workbook.cell(id, at)).toEqual(old.workbook.cell(id, at));
  for (const snapshot of [old, next]) {
    const frame = createWorkbookGridFrame(snapshot, viewport).frame;
    const cells = frame.cellPanes.flatMap(pane => pane.cells).filter(cell => cell.bounds.topLeft.row === 0 && cell.bounds.topLeft.col === 0);
    expect(cells).toHaveLength(1);
    expect(cells[0]).toMatchObject(snapshot === old ? {textColor: "#000000", backgroundColor: "#4472c4"} : {textColor: "#cc0000", backgroundColor: "#00aa00"});
    const print = createSpreadsheetPrintPreviewViewModel(getWorkbookPrintReadModel(snapshot), {measureTextWidthPx: (text, font) => text.length * font.sizePt});
    expect(print.pages).toHaveLength(1); expect(print.pages[0].cells).toHaveLength(1); expect(print.pages[0].borders).toHaveLength(1);
    expect(print.pages[0].cells[0].textColor).toBe(snapshot === old ? "#000000" : "#cc0000");
    expect(print.pages[0].borders[0]).toMatchObject({color: snapshot === old ? "#4472c4" : "#00aa00", lineStyle: "dashed"});
    const borders = frame.overlayCommandGroups.flat().filter(item => item.command.kind === "line" && item.command.color === (snapshot === old ? "#4472c4" : "#00aa00"));
    expect(borders).toHaveLength(1);
  }
  session.selectCell("sheet-2", at);
  const inactive = createWorkbookGridFrame(session.snapshot(), viewport).frame.cellPanes.flatMap(pane => pane.cells).filter(cell => cell.bounds.topLeft.row === 0 && cell.bounds.topLeft.col === 0);
  expect(inactive).toHaveLength(1); expect(inactive[0]).toMatchObject({textColor: "#cc0000", backgroundColor: "#00aa00"});
  session.beginEdit(); expect(createWorkbookGridFrame(session.snapshot(), viewport).editor?.textColor).toBe("#cc0000");
  session.cancelEdit(); await session.undo();
  expect(session.snapshot().workbook.colorTheme).toEqual(OFFICE_COLOR_THEME);
  await session.redo(); expect(session.snapshot().workbook.colorTheme.colors.dk1).toBe("#cc0000");
  session.dispose();
});
