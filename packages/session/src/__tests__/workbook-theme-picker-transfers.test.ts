import {expect, it} from "vitest";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookPrintReadModel} from "../workbook-print-read-model";
const at = {row: 0, col: 0}, id = "sheet-1";
it("retains tinted font fill and borders across sheet painting, formats clipboard and native continuation", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const format = {textColor: {kind: "theme", slot: "dk1", tint: 0.5}, bgColor: {kind: "theme", slot: "dk1", tint: -0.5}} as const;
  await session.pasteText("=10+20"); await session.formatSelection(format);
  session.setBorderStyle({color: {kind: "theme", slot: "dk1", tint: 0.5}, width: 3, lineStyle: "double"});
  await session.applyBorderPreset("outer");
  expect(session.captureFormatPainter().status).toBe("captured");
  await session.createSheet("Painted");
  const target = session.snapshot().activeSheetId;
  await session.pasteText("42");
  expect((await session.paintFormats()).status).toBe("committed");
  session.goTo("C3"); await session.pasteText("99");
  session.goTo("A1"); session.copySelection(); session.goTo("C3");
  expect((await session.pasteSpecial({mode: "formats", operation: "none", skipBlanks: false, transpose: false})).status).toBe("committed");
  const before = session.snapshot();
  expect(before.workbook.sheets).toHaveLength(2);
  expect(before.workbook.document().sheets[target].cells).toHaveLength(2);
  expect(Object.keys(before.workbook.sheet(target).borderEdges)).toHaveLength(8);
  await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: OFFICE_COLOR_THEME,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#808080"}}});
  for (const [sheet, coord] of [[id, at], [target, at], [target, {row: 2, col: 2}]] as const) {
    expect(session.snapshot().workbook.cell(sheet, coord)?.format).toEqual(format);
    expect(session.snapshot().workbook.format(sheet, coord).format).toMatchObject({textColor: {hex: "#bfbfbf"}, bgColor: {hex: "#404040"}});
  }
  expect(session.snapshot().workbook.cell(id, at)?.input).toBe("=10+20");
  expect(session.snapshot().workbook.cell(target, at)?.input).toBe("42");
  expect(session.snapshot().workbook.cell(target, {row: 2, col: 2})?.input).toBe("99");
  expect(session.snapshot().workbook.sheet(target).borderEdges["h:2:2"].end?.style).toEqual({color: {kind: "theme", slot: "dk1", tint: 0.5}, width: 3, lineStyle: "double"});
  const printed = getWorkbookPrintReadModel(session.snapshot());
  expect(printed.sheets).toHaveLength(1);
  expect(printed.sheets[0].cells).toHaveLength(2);
  expect(printed.sheets[0].cells.map(cell => cell.format)).toEqual([
    {textColor: "#bfbfbf", bgColor: "#404040"}, {textColor: "#bfbfbf", bgColor: "#404040"}]);
  expect(Object.keys(printed.sheets[0].borderEdges)).toHaveLength(8);
  expect(printed.sheets[0].borderEdges["h:2:2"].end?.style).toEqual({color: {hex: "#bfbfbf"}, width: 3, lineStyle: "double"});
  expect(getWorkbookPrintReadModel(before).sheets[0].borderEdges["h:2:2"].end?.style.color).toEqual({hex: "#7f7f7f"});
  const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(session.snapshot().workbook.document())), {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.session.snapshot().workbook.document()).toEqual(session.snapshot().workbook.document());
  await loaded.session.execute({kind: "workbook.setColorTheme", expectedColorTheme: loaded.session.snapshot().workbook.colorTheme,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#404040"}}});
  expect(loaded.session.snapshot().workbook.format(target, at).format).toMatchObject({textColor: {hex: "#9f9f9f"}, bgColor: {hex: "#202020"}});
  expect(before.workbook.format(target, at).format).toMatchObject({textColor: {hex: "#7f7f7f"}, bgColor: {hex: "#000000"}});
  loaded.session.dispose(); session.dispose();
});
