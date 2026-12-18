import {afterEach, expect, it} from "vitest";
import {OFFICE_COLOR_THEME} from "@msheet/core/colors";
import type {CellTextRun} from "@msheet/core/types";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession} from "../workbook-session";
import {getWorkbookCellReadModel, getWorkbookCellReadModels} from "../workbook-cell-read-model";
import {getWorkbookEditorReadModel} from "../workbook-editor-read-model";
import {resolveCellTextRuns} from "../resolve-cell-text-runs";
import {formatCellDisplay} from "../cell-display";

const sheetId = "sheet-1", point = {row: 0, col: 0};
const sessions: WorkbookSession[] = [];
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
async function fixture(value = "Hello", runs: readonly CellTextRun[] = [{text: "He", font: {bold: true}}, {text: "llo"}], format?: {fontFamily: string; fontSize: number}) {
  const seed = createWorkbookSession({rows: 12, cols: 8}, () => {});
  await seed.execute({kind: "cells.write", sheetId, writes: [{...point, input: value}]});
  if (format) await seed.formatSelection(format);
  const document = JSON.parse(JSON.stringify(seed.snapshot().workbook.document())); seed.dispose();
  document.sheets[sheetId].cells[0].data.content.runs = runs;
  const loaded = loadWorkbookSession(document, {resultAgreement: "strict"}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  sessions.push(loaded.session); return loaded.session;
}
const model = (session: WorkbookSession) => getWorkbookCellReadModel(session.snapshot(), point);
it.each([
  {format: undefined, text: "Hello", runs: [{text: "He", font: {bold: true}}, {text: "llo"}]},
  {format: '0;0;0;"pre"@" post"', text: "preHello post", runs: [{text: "pre"}, {text: "He", font: {bold: true}}, {text: "llo post"}]},
  {format: '0;0;0;"N/A"', text: "N/A", runs: undefined},
  {format: '0;0;0;*x@', text: "Hello", runs: undefined},
  {format: '0;0;0;@@', text: "HelloHello", runs: undefined},
  {format: ';;;', text: "", runs: undefined},
])("uses explicit text offsets for $format", async ({format, text, runs}) => {
  const session = await fixture();
  if (format) await session.formatSelection({displayFormat: format});
  const result = model(session);
  expect(result.display.text).toBe(text); expect(result.display.runs).toEqual(runs);
  if (runs) {expect(result.display.runs).toHaveLength(runs.length); expect(result.display.runs!.map(run => run.text).join("")).toBe(text);}
  expect(formatCellDisplay({input: "Hello", value: "Hello", source: {kind: "text"}})).toEqual({text: "Hello", valueOffset: 0});
});
it("does not mistake a literal containing the value for a text placeholder", async () => {
  const session = await fixture("A", [{text: "A", font: {bold: true}}]);
  await session.formatSelection({displayFormat: '0;0;0;"N/A"'});
  expect(model(session).display).toEqual({text: "N/A"});
});
it("keeps fontless overrides absent and leaves the shared display cache unmodified", async () => {
  const display = formatCellDisplay({input: "Hello", value: "Hello", source: {kind: "text"}});
  const runs = resolveCellTextRuns({value: "Hello", source: {kind: "text"}, richText: [{text: "He"}, {text: "llo"}]}, display, OFFICE_COLOR_THEME);
  expect(runs).toEqual([{text: "Hello"}]);
  expect(runs).toHaveLength(1);
  expect(runs!.map(run => run.text).join("")).toBe("Hello");
  expect(display).toEqual({text: "Hello", valueOffset: 0});
  const session = await fixture();
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "Hello"}]});
  expect(model(session).display.runs).toHaveLength(2);
  expect(getWorkbookCellReadModel(session.snapshot(), {row: 1, col: 0}).display.runs).toBeUndefined();
});
it("resolves theme run colours like cell colours and re-resolves captured batch reads after theme changes", async () => {
  const session = await fixture("Hello", [{text: "He", font: {textColor: {kind: "theme", slot: "accent1"}}}, {text: "llo"}]);
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "Hello"}]});
  await session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {textColor: {kind: "theme", slot: "accent1"}}}]});
  const bounds = {topLeft: point, bottomRight: {row: 0, col: 1}};
  const before = getWorkbookCellReadModels(session.snapshot(), bounds);
  expect(before).toHaveLength(2); expect(before[1].textColor).toBe("#4472c4");
  expect(before[0].display.runs).toEqual([{text: "He", font: {textColor: "#4472c4"}}, {text: "llo"}]);
  await session.execute({kind: "workbook.setColorTheme", expectedColorTheme: OFFICE_COLOR_THEME,
    colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, accent1: "#123456"}}});
  const after = getWorkbookCellReadModels(session.snapshot(), bounds);
  expect(after).toHaveLength(2); expect(after[1].textColor).toBe("#123456");
  expect(after[0].display.runs).toEqual([{text: "He", font: {textColor: "#123456"}}, {text: "llo"}]);
  expect(after[0].display.runs!.map(run => run.text).join("")).toBe("Hello");
  expect(before[0].display.runs).toEqual([{text: "He", font: {textColor: "#4472c4"}}, {text: "llo"}]);
});
it("does not propagate source runs through formulas or pivot report cells", async () => {
  const session = await fixture();
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "=A1"}, {row: 0, col: 1, input: "Sales"}, {row: 1, col: 1, input: "10"}]});
  expect(getWorkbookCellReadModel(session.snapshot(), {row: 1, col: 0}).display).toEqual({text: "Hello", valueOffset: 0});
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: {start: point, end: {row: 1, col: 1}}, fieldIds: ["label", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["label"], columnFieldIds: [], filters: [], measures: [{id: "total", sourceFieldId: "sales", caption: "Total Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const report = getWorkbookCellReadModels(session.snapshot(), {topLeft: {row: 0, col: 4}, bottomRight: {row: 2, col: 5}});
  expect(report).toHaveLength(6); expect(report.map(cell => cell.display.runs)).toEqual([undefined, undefined, undefined, undefined, undefined, undefined]);
});
it("keeps an untouched edit plain in the editor and retains runs on commit", async () => {
  const session = await fixture(); await session.formatSelection({fontSize: 16, fontFamily: "Arial", italic: true});
  const before = session.snapshot().workbook.document();
  session.beginEdit();
  const editor = getWorkbookEditorReadModel(session.snapshot())!;
  expect(editor.edit.input).toBe("Hello");
  expect(editor.formulaAssist.refTextSegments).toEqual([{text: "Hello"}]);
  expect(editor.cell.cell?.format).toMatchObject({fontSize: 16, fontFamily: "Arial", italic: true});
  expect((await session.commitEdit())?.status).toBe("unchanged");
  expect(session.snapshot().editing).toBeNull();
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect(model(session).display.runs).toEqual([{text: "He", font: {bold: true}}, {text: "llo"}]);
});

it("publishes normalised run overrides and merges adjacent equal segments", async () => {
  const session = await fixture("Hello", [
    {text: "H", font: {fontFamily: " ", fontSize: 11.5}},
    {text: "e", font: {fontSize: 12}},
    {text: "l", font: {fontFamily: " "}},
    {text: "l", font: {}}, {text: "o"},
  ], {fontFamily: "Arial", fontSize: 11.5});
  expect(model(session).cell?.format).toMatchObject({fontFamily: "Arial", fontSize: 12});
  expect(model(session).display.runs).toEqual([{text: "He", font: {fontSize: 12}}, {text: "llo"}]);
  expect(model(session).display.runs).toHaveLength(2);
  expect(model(session).display.runs!.map(run => run.text).join("")).toBe("Hello");
  const display = {text: "Hello", valueOffset: 0};
  expect(resolveCellTextRuns({value: "Hello", source: {kind: "text"}, richText: [
    {text: "He", font: {fontFamily: " Arial ", fontSize: 11.5}},
    {text: "llo", font: {fontFamily: "Arial", fontSize: 12}},
  ]}, display, OFFICE_COLOR_THEME)).toEqual([{text: "Hello", font: {fontFamily: "Arial", fontSize: 12}}]);
  expect(resolveCellTextRuns({value: "Hello", source: {kind: "text"}, richText: [
    {text: "Hello", font: {fontFamily: " ", fontSize: Number.NaN}},
  ]}, display, OFFICE_COLOR_THEME)).toEqual([{text: "Hello"}]);
});
it("styles only the placeholder value at UTF-16 offset eight", async () => {
  const session = await fixture("Hello", [{text: "Hello", font: {bold: true}}]);
  await session.formatSelection({displayFormat: '0;0;0;"😀@Hello"@"@"'});
  const display = model(session).display;
  expect(display.text).toBe("😀@HelloHello@");
  expect(display.valueOffset).toBe(8);
  expect(display.runs).toHaveLength(3);
  expect(display.runs).toEqual([{text: "😀@Hello"}, {text: "Hello", font: {bold: true}}, {text: "@"}]);
  expect(display.runs!.map(run => run.text).join("")).toBe("😀@HelloHello@");
});
