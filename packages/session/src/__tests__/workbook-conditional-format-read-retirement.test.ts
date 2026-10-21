import {presentCellFormat} from "@msheet/core/cell-format";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import type {ConditionalFormatRelativeDateOperator} from "@msheet/core/types";
import {createWorkbookSession, createWorkbookConditionalFormatCommand, getWorkbookCellReadModel, type WorkbookSession} from "../runtime";
const sessions: WorkbookSession[] = [];
afterEach(() => {for (const s of sessions.splice(0)) s.dispose(); vi.useRealTimers();});
function fixture() {const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;}); sessions.push(s); return s;}
it("keeps authored formatting separate from the applied conditional style", async () => {
  const s = fixture(); await s.pasteText("4\n8");
  await s.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 1, col: 0, format: {bold: true}}]});
  s.goTo("A1:A2");
  expect((await s.execute(createWorkbookConditionalFormatCommand(s.snapshot(), {condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bgColor: "#fce8e6", textColor: "#a50e0e"}}))).status).toBe("committed");
  const workbook = s.snapshot().workbook;
  expect(workbook.cell("sheet-1", {row: 1, col: 0})?.format).toEqual({bold: true});
  expect(presentCellFormat(workbook.format("sheet-1", {row: 0, col: 0}).format)?.bgColor).toBeUndefined();
  expect(presentCellFormat(workbook.format("sheet-1", {row: 1, col: 0}).format)).toMatchObject({bold: true, bgColor: "#fce8e6", textColor: "#a50e0e"});
});
it("exposes conditional styles in session cell read models without altering stored formats", async () => {
  const s = fixture(); await s.pasteText("4\n8"); s.goTo("A1:A2");
  await s.execute(createWorkbookConditionalFormatCommand(s.snapshot(), {condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bgColor: "#fce8e6", textColor: "#a50e0e"}}));
  const snapshot = s.snapshot();
  expect(presentCellFormat(snapshot.workbook.format("sheet-1", {row: 0, col: 0}).format)?.bgColor).toBeUndefined();
  expect(presentCellFormat(snapshot.workbook.format("sheet-1", {row: 1, col: 0}).format)).toMatchObject({bgColor: "#fce8e6", textColor: "#a50e0e"});
  expect(getWorkbookCellReadModel(snapshot, {row: 1, col: 0}).cell?.format).toMatchObject({bgColor: "#fce8e6", textColor: "#a50e0e"});
  expect(snapshot.workbook.cell("sheet-1", {row: 1, col: 0})?.format).toBeUndefined();
});
it("evaluates named and absolute cross-sheet operands", async () => {
  const s = fixture(); await s.pasteText("7\t10\n12");
  expect((await s.createSheet("Input Data")).status).toBe("committed"); await s.pasteText("8");
  expect((await s.execute({kind: "name.setRange", name: "Limit", sheetId: "sheet-1", start: {row: 0, col: 1}, end: {row: 0, col: 1}})).status).toBe("committed");
  s.activateSheet("sheet-1"); s.goTo("A1:A2");
  for (const [formula, format] of [["=Limit", {bgColor: "#fce8e6"}], ["='Input Data'!$A$1", {textColor: "#0b8043"}]] as const)
    expect((await s.execute(createWorkbookConditionalFormatCommand(s.snapshot(), {condition: {type: "cellValue", operator: "greaterThan", value: {kind: "formula", formula}}, format}))).status).toBe("committed");
  expect(presentCellFormat(s.snapshot().workbook.format("sheet-1", {row: 0, col: 0}).format)?.bgColor).toBeUndefined();
  expect(presentCellFormat(s.snapshot().workbook.format("sheet-1", {row: 0, col: 0}).format)?.textColor).toBe("#000000");
  expect(presentCellFormat(s.snapshot().workbook.format("sheet-1", {row: 1, col: 0}).format)).toMatchObject({bgColor: "#fce8e6", textColor: "#0b8043"});
});
it("evaluates all relative-date operators against the captured clock", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date(2026, 3, 28, 12));
  const inputs = ["2026-03-31", "2026-04-21", "2026-04-22", "2026-04-26", "2026-04-27", "2026-04-28", "2026-04-29", "2026-05-01", "2026-05-03"];
  const cases: [ConditionalFormatRelativeDateOperator, number[]][] = [
    ["yesterday", [4]], ["today", [5]], ["tomorrow", [6]], ["last7Days", [2, 3, 4, 5]], ["lastWeek", [1, 2]],
    ["thisWeek", [3, 4, 5, 6, 7]], ["nextWeek", [8]], ["lastMonth", [0]], ["thisMonth", [1, 2, 3, 4, 5, 6]], ["nextMonth", [7, 8]],
  ];
  for (const [operator, matches] of cases) {
    const s = fixture(); await s.execute({kind: "workbook.setSettings", settings: {locale: "en-US"}});
    await s.pasteText(inputs.join("\n")); s.goTo("A1:A9");
    expect((await s.execute(createWorkbookConditionalFormatCommand(s.snapshot(), {condition: {type: "date", operator}, format: {bgColor: "#fce8e6"}}))).status).toBe("committed");
    for (let row = 0; row < inputs.length; row++) expect(presentCellFormat(s.snapshot().workbook.format("sheet-1", {row, col: 0}).format)?.bgColor, `${operator} row ${row}`).toBe(matches.includes(row) ? "#fce8e6" : undefined);
  }
});
it("uses the French first day of week for relative-date rules", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date(2026, 3, 28, 12));
  const s = fixture(); await s.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR"}});
  await s.pasteText("2026-04-26\n2026-04-27"); s.goTo("A1:A2");
  expect((await s.execute(createWorkbookConditionalFormatCommand(s.snapshot(), {condition: {type: "date", operator: "thisWeek"}, format: {bgColor: "#fce8e6"}}))).status).toBe("committed");
  expect(presentCellFormat(s.snapshot().workbook.format("sheet-1", {row: 0, col: 0}).format)?.bgColor).toBeUndefined();
  expect(presentCellFormat(s.snapshot().workbook.format("sheet-1", {row: 1, col: 0}).format)?.bgColor).toBe("#fce8e6");
});
