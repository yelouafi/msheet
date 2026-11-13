import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookCellReadModel, getWorkbookCellReadModels} from "../workbook-cell-read-model";
import {getWorkbookPrintReadModel} from "../workbook-print-read-model";
import {getWorkbookFormulaBarReadModel} from "../workbook-formula-bar";
import {getDisplayFormatMenuSections, getDisplayFormatPreview, getDisplayFormatUiLabel, isCustomDisplayFormatValue} from "../display-format-menu";
import {getWorkbookPivotAxisFilterReadModel} from "../workbook-pivot-axis-filter";

const sheetId = "sheet-1", coord = {row: 0, col: 0};
async function fixture(locale: string, displayFormat = "m/d/yy") {
  const session = createWorkbookSession({rows: 20, cols: 10, settings: {locale}}, error => {throw error;});
  await session.execute({kind: "cells.write", sheetId, writes: [{...coord, input: "45293"}]});
  await session.formatSelection({displayFormat});
  return session;
}

it("publishes literal fallback for unrepresentable regional dates in grid and clipboard", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10, settings: {locale: "fr-FR"}}, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "1000000000"}, {row: 1, col: 0, input: "-1000000000"},
      {row: 2, col: 0, input: "1000000000"}, {row: 3, col: 0, input: "-1000000000"},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      {row: 0, col: 0, format: {displayFormat: "m/d/yy"}},
      {row: 1, col: 0, format: {displayFormat: "m/d/yy"}},
      {row: 2, col: 0, format: {displayFormat: "m/d/yy h:mm"}},
      {row: 3, col: 0, format: {displayFormat: "m/d/yy h:mm"}},
    ]})).status).toBe("committed");
    const cells = getWorkbookCellReadModels(session.snapshot(), {topLeft: coord, bottomRight: {row: 3, col: 0}});
    expect(cells).toHaveLength(4);
    expect(cells.map(cell => cell.display)).toEqual([
      {text: "NaN/NaN/NaN"}, {text: "NaN/NaN/NaN"},
      {text: "NaN/NaN/NaN 0:00"}, {text: "NaN/NaN/NaN 0:00"},
    ]);
    await session.selectCell(sheetId, {row: 3, col: 0}, true);
    expect(session.copySelection()).toMatchObject({status: "copied", text: "NaN/NaN/NaN\nNaN/NaN/NaN\nNaN/NaN/NaN 0:00\nNaN/NaN/NaN 0:00"});
  } finally {session.dispose();}
});

it.each([["en-US", "1/2/2024", "1/2/2024"], ["fr-FR", "02/01/2024", "2/1/2024"]])(
  "publishes regional grid, clipboard, Find Values and F2 spelling in %s", async (locale, text, editor) => {
  const session = await fixture(locale);
  try {
    const before = session.snapshot();
    expect(getWorkbookCellReadModel(before, coord).display).toEqual({text});
    const cells = getWorkbookCellReadModels(before, {topLeft: coord, bottomRight: coord});
    expect(cells).toHaveLength(1);
    expect(cells[0].display).toEqual({text});
    expect(session.copySelection()).toMatchObject({status: "copied", text});
    const matches = session.snapshot().workbook.findCells({query: text, lookIn: "values", matchEntireCell: true});
    expect(matches).toHaveLength(1);
    expect(matches[0]).toMatchObject({address: "A1"});
    expect(getWorkbookFormulaBarReadModel(session.snapshot()).input).toBe(editor);
    session.beginEdit();
    expect(session.snapshot().editing?.input).toBe(editor);
    session.cancelEdit();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", dateOrderPreference: "ymd"}});
    expect(getWorkbookCellReadModel(session.snapshot(), coord).display).toEqual({text: "2024/01/02"});
    expect(getWorkbookCellReadModel(before, coord).display).toEqual({text});
  } finally {session.dispose();}
});

it.each([["en-US", "1/2/2024"], ["fr-FR", "02/01/2024"]])("prints regional cell formats in %s", async (locale, text) => {
  const session = await fixture(locale);
  try {
    const model = getWorkbookPrintReadModel(session.snapshot());
    expect(model.sheets).toHaveLength(1);
    expect(model.sheets[0].cells).toHaveLength(1);
    expect(model.sheets[0].cells[0].text).toBe(text);
  } finally {session.dispose();}
});

it.each([["en-US", "1/2/2024"], ["fr-FR", "02/01/2024"]])("renders conditional-format regional dates in %s", async (locale, text) => {
  const session = await fixture(locale, "0");
  try {
    expect((await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: coord, end: coord}], condition: {type: "formula", formula: "=TRUE"}, format: {displayFormat: "m/d/yy"},
    }})).status).toBe("committed");
    expect(session.snapshot().workbook.document().sheets[sheetId].conditionalFormats).toHaveLength(1);
    expect(getWorkbookCellReadModel(session.snapshot(), coord).display).toEqual({text});
  } finally {session.dispose();}
});

it.each([["en-US", "9/26/2008"], ["fr-FR", "26/09/2008"]])("applies the Date menu code and regional preview in %s", async (locale, preview) => {
  const session = await fixture(locale, "0");
  try {
    const sections = getDisplayFormatMenuSections({currencySymbol: "$", locale, dateOrderPreference: "browser"});
    expect(sections).toHaveLength(5);
    const options = sections.flat();
    expect(options).toHaveLength(12);
    const date = options.find(option => option.id === "date")!;
    expect(date.displayFormat).toBe("m/d/yy");
    expect(getDisplayFormatPreview(date, locale, "browser", "", "", undefined)).toBe(preview);
    expect((await session.formatSelection({displayFormat: date.displayFormat})).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, coord)?.format?.displayFormat).toBe("m/d/yy");
    expect(getDisplayFormatUiLabel("m/d/yy", "$", locale, "browser", key => key)).toBe("toolbar.displayFormat.date");
    expect(getDisplayFormatUiLabel("d/m/yyyy", "$", locale, "browser", key => key)).toBe("toolbar.displayFormat.custom");
    expect(isCustomDisplayFormatValue("d/m/yyyy", "$", locale, "browser")).toBe(true);
  } finally {session.dispose();}
});

it("recomputes pivot member date order but retains the captured locale (known gap)", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10, settings: {locale: "en-US"}}, error => {throw error;});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Date"}, {row: 1, col: 0, input: "45293"}]});
    await session.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {displayFormat: "m/d/yy"}}]});
    expect((await session.execute({kind: "pivot.create", name: "Dates", sheetId, anchor: {row: 5, col: 3},
      source: {kind: "range", sheetId, range: {start: coord, end: {row: 1, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["date"], columnFieldIds: [], filters: [], measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count"}]},
    })).status).toBe("committed");
    const labels = () => getWorkbookPivotAxisFilterReadModel(session.snapshot(), "pivot-1", "date")?.members.map(member => member.label);
    expect(labels()).toEqual(["1/2/2024"]);
    await session.execute({kind: "workbook.setSettings", settings: {dateOrderPreference: "dmy"}});
    expect(labels()).toEqual(["2/1/2024"]);
    await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", dateOrderPreference: "browser"}});
    expect(session.snapshot().workbook.settings.locale).toBe("fr-FR");
    // Member read models use the retained capture locale until a refresh.
    expect(labels()).toEqual(["1/2/2024"]);
  } finally {session.dispose();}
});
