import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookCellReadModel} from "../workbook-cell-read-model";
import {getWorkbookToolbarFillReadModel} from "../workbook-toolbar-fill";
import {getWorkbookTableFilterMenuReadModel} from "../workbook-table-filter-menu";
import {getWorkbookTableFilterHeadersReadModel} from "../workbook-table-filter";
import {formatCellDisplay, __resetDisplayCacheForTests} from "../cell-display";

const sheetId = "sheet-1", coord = {row: 0, col: 0};
it.each(["en-US", "fr-FR"])("General after typed date publishes serial grid/editor and exact undo in %s", async locale => {
  const s = createWorkbookSession({rows: 20, cols: 10, settings: {locale}}, error => {throw error;});
  try {
    s.beginEdit("2024-01-02");
    expect((await s.commitEdit())?.status).toBe("committed");
    const before = s.snapshot().workbook.document();
    expect(getWorkbookCellReadModel(s.snapshot(), coord).display.text).toBe(locale === "en-US" ? "1/2/2024" : "02/01/2024");
    expect((await s.formatSelection({displayFormat: "General"})).status).toBe("committed");
    expect(getWorkbookCellReadModel(s.snapshot(), coord).display).toEqual({text: "45293"});
    expect(s.snapshot().workbook.cellEditorInput(sheetId, coord)).toBe("45293");
    expect(s.snapshot().workbook.cells(sheetId, {start: coord, end: coord})).toHaveLength(1);
    await s.execute({kind: "cells.clearFormatting", sheetId, ranges: [{start: coord, end: coord}]});
    expect(getWorkbookCellReadModel(s.snapshot(), coord).display).toEqual({text: "45293"});
    expect(s.snapshot().workbook.cellEditorInput(sheetId, coord)).toBe("45293");
    await s.undo();
    await s.undo();
    expect(s.snapshot().workbook.document()).toEqual(before);
    expect(getWorkbookCellReadModel(s.snapshot(), coord).display.text).toBe(locale === "en-US" ? "1/2/2024" : "02/01/2024");
    s.copySelection(); s.goTo("B1");
    expect((await s.pasteSpecial({mode: "values", operation: "none", transpose: false, skipBlanks: false}))?.status).toBe("committed");
    expect(getWorkbookCellReadModel(s.snapshot(), {row: 0, col: 1}).display).toEqual({text: "45293"});
    expect(s.snapshot().workbook.cellEditorInput(sheetId, {row: 0, col: 1})).toBe("45293");
    expect(s.snapshot().workbook.cells(sheetId, {start: coord, end: {row: 0, col: 1}})).toHaveLength(2);
  } finally {s.dispose();}
});

it.each(["en-US", "fr-FR"])("filter grouping and Series defaults follow effective date format in %s", async locale => {
  const s = createWorkbookSession({rows: 20, cols: 10, settings: {locale}}, error => {throw error;});
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Date"}, {row: 1, col: 0, input: "2024-01-02"}]});
    await s.execute({kind: "table.create", sheetId, start: coord, end: {row: 1, col: 0}});
    const headers = getWorkbookTableFilterHeadersReadModel(s.snapshot()); expect(headers).toHaveLength(1);
    const header = headers[0];
    s.goTo("A2:A4");
    for (const displayFormat of ["General", "m/d/yy"]) {
      await s.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {displayFormat}}]});
      const menu = getWorkbookTableFilterMenuReadModel(s.snapshot(), header.tableId, header.columnId);
      expect(menu.status).toBe("available"); if (menu.status !== "available") throw Error("Missing menu");
      expect(menu.columnValueType).toBe(displayFormat === "General" ? "number" : "date");
      expect(menu.options).toHaveLength(1);
      expect(menu.options[0]).toMatchObject({label: displayFormat === "General" ? "45293" : locale === "en-US" ? "1/2/2024" : "02/01/2024", count: 1, criterion: {type: "equals", value: 45293}});
      expect(getWorkbookToolbarFillReadModel(s.snapshot()).series.defaultSeriesType).toBe(displayFormat === "General" ? "number" : "date");
    }
  } finally {s.dispose();}
});

it("display cache shares results across temporal provenance with the same effective format", () => {
  __resetDisplayCacheForTests();
  const cell = {input: "45293", value: {kind: "number" as const, value: 45293}, format: {displayFormat: "General"}};
  const numeric = formatCellDisplay(cell, "en-US");
  expect(numeric).toEqual({text: "45293"});
  expect(formatCellDisplay({...cell, source: {kind: "temporal", temporalKind: "date"}}, "en-US")).toBe(numeric);
});

it.each(["en-US", "fr-FR"])("publishes typed pivot date members through the grid in %s", async locale => {
  const s = createWorkbookSession({rows: 20, cols: 10, settings: {locale}}, error => {throw error;});
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Date"}, {row: 1, col: 0, input: "2024-01-02"}]});
    for (const grouped of [false, true]) {
      const col = grouped ? 6 : 3;
      expect((await s.execute({kind: "pivot.create", name: grouped ? "Grouped" : "Dates", sheetId, anchor: {row: 5, col},
        source: {kind: "range", sheetId, range: {start: coord, end: {row: 1, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"},
        definition: {rowFieldIds: ["date"], columnFieldIds: [], filters: [],
          measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count"}],
          ...(grouped ? {dateGroupings: [{fieldId: "date", levels: ["day"]}]} : {})},
      })).status).toBe("committed");
      expect(s.snapshot().workbook.cells(sheetId, {start: {row: 5, col}, end: {row: 7, col: col + 1}})).toHaveLength(6);
      expect(getWorkbookCellReadModel(s.snapshot(), {row: 6, col}).display.text)
        .toBe(grouped ? "2024-01-02" : locale === "en-US" ? "1/2/2024" : "02/01/2024");
    }
  } finally {s.dispose();}
});

it("pivot classification and member display use an inherited date format", async () => {
  const s = createWorkbookSession({rows: 20, cols: 10, settings: {locale: "en-US"}}, error => {throw error;});
  try {
    await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Date"}, {row: 1, col: 0, input: "45293"}]});
    await s.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: coord, end: {row: 1048575, col: 0}}], format: {displayFormat: "m/d/yy"}});
    expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: 0})?.format).toBeUndefined();
    expect((await s.execute({kind: "pivot.create", name: "Dates", sheetId, anchor: {row: 5, col: 3},
      source: {kind: "range", sheetId, range: {start: coord, end: {row: 1, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["date"], columnFieldIds: [], filters: [],
        measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count"}]},
    })).status).toBe("committed");
    const pivot = s.snapshot().workbook.pivotEditor("pivot-1");
    expect(pivot?.retained?.fields).toEqual([{id: "date", name: "Date", sourceColumn: 0, kind: "date", displayFormat: "m/d/yy"}]);
    expect(s.snapshot().workbook.cells(sheetId, {start: {row: 5, col: 3}, end: {row: 7, col: 4}})).toHaveLength(6);
    expect(getWorkbookCellReadModel(s.snapshot(), {row: 6, col: 3}).display.text).toBe("1/2/2024");
  } finally {s.dispose();}
});

it.each(["en-US", "fr-FR"])("manual pivot date grouping retains regional dates for ungrouped typed members in %s", async locale => {
  const s = createWorkbookSession({rows: 20, cols: 10, settings: {locale}}, error => {throw error;});
  try {
    await s.execute({kind: "cells.write", sheetId, writes: ["Date", "2024-01-02", "2024-01-03", "2024-01-04"].map((input, row) => ({row, col: 0, input}))});
    expect((await s.execute({kind: "pivot.create", name: "Grouped dates", sheetId, anchor: {row: 5, col: 3},
      source: {kind: "range", sheetId, range: {start: coord, end: {row: 3, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["date"], columnFieldIds: [], filters: [],
        measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count"}],
        manualGroupings: [{fieldId: "date", fieldName: "Date groups", groups: [{id: "other", name: "Other dates",
          items: [{kind: "number", value: 45294}, {kind: "number", value: 45295}]}]}]},
    })).status).toBe("committed");
    expect(s.snapshot().workbook.cells(sheetId, {start: {row: 5, col: 3}, end: {row: 8, col: 4}})).toHaveLength(8);
    expect([6, 7].map(row => getWorkbookCellReadModel(s.snapshot(), {row, col: 3}).display.text))
      .toEqual([locale === "en-US" ? "1/2/2024" : "02/01/2024", "Other dates"]);
  } finally {s.dispose();}
});

it.each(["row", "column"] as const)("filter and Series inherit %s date formats and explicit General masks them", async axis => {
  for (const locale of ["en-US", "fr-FR"]) {
    const s = createWorkbookSession({rows: 20, cols: 10, settings: {locale}}, error => {throw error;});
    try {
      await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Date"}, {row: 1, col: 0, input: "45293"}]});
      await s.execute({kind: "table.create", sheetId, start: coord, end: {row: 1, col: 0}});
      const axisRange = axis === "column" ? {start: coord, end: {row: 1048575, col: 0}}
        : {start: {row: 1, col: 0}, end: {row: 1, col: 16383}};
      expect((await s.execute({kind: "cells.formatRanges", sheetId, ranges: [axisRange], format: {displayFormat: "m/d/yy"}})).status).toBe("committed");
      expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: 0})).toMatchObject({source: {kind: "number"}});
      expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: 0})?.format).toBeUndefined();
      const headers = getWorkbookTableFilterHeadersReadModel(s.snapshot()); expect(headers).toHaveLength(1);
      s.goTo("A2:A4");
      for (const general of [false, true]) {
        if (general) await s.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {displayFormat: "General"}}]});
        const menu = getWorkbookTableFilterMenuReadModel(s.snapshot(), headers[0].tableId, headers[0].columnId);
        expect(menu.status).toBe("available"); if (menu.status !== "available") throw Error("Missing menu");
        expect(menu.columnValueType).toBe(general ? "number" : "date");
        expect(menu.options).toHaveLength(1);
        expect(menu.options[0]).toMatchObject({label: general ? "45293" : locale === "en-US" ? "1/2/2024" : "02/01/2024", count: 1,
          criterion: {type: "equals", value: 45293}});
        expect(getWorkbookToolbarFillReadModel(s.snapshot()).series.defaultSeriesType).toBe(general ? "number" : "date");
      }
    } finally {s.dispose();}
  }
});

it.each(["compact", "outline"] as const)("a second pivot captures inherited dates from %s generated members", async reportLayout => {
  for (const locale of ["en-US", "fr-FR"]) {
    const s = createWorkbookSession({rows: 30, cols: 12, settings: {locale}}, error => {throw error;});
    try {
      await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Serial"}, {row: 1, col: 0, input: "45293"}]});
      await s.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 0, col: 3}, end: {row: 1048575, col: 3}}], format: {displayFormat: "m/d/yy"}});
      const definition = {rowFieldIds: ["date"], columnFieldIds: [], filters: [],
        measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count" as const}]};
      expect((await s.execute({kind: "pivot.create", name: "Pivot A", sheetId, anchor: {row: 5, col: 3},
        source: {kind: "range", sheetId, range: {start: coord, end: {row: 1, col: 0}}, fieldIds: ["date"], refreshPolicy: "manual"},
        definition: {...definition, reportLayout},
      })).status).toBe("committed");
      expect(s.snapshot().workbook.pivotEditor("pivot-1")?.retained?.fields).toEqual([{id: "date", name: "Serial", sourceColumn: 0, kind: "number"}]);
      expect(s.snapshot().workbook.cells(sheetId, {start: {row: 5, col: 3}, end: {row: 7, col: 4}})).toHaveLength(6);
      expect(s.snapshot().workbook.cell(sheetId, {row: 6, col: 3})?.format).toEqual(reportLayout === "compact" ? {indent: 0} : undefined);
      expect(getWorkbookCellReadModel(s.snapshot(), {row: 6, col: 3}).display.text).toBe(locale === "en-US" ? "1/2/2024" : "02/01/2024");
      expect((await s.execute({kind: "pivot.create", name: "Pivot B", sheetId, anchor: {row: 10, col: 6},
        source: {kind: "range", sheetId, range: {start: {row: 5, col: 3}, end: {row: 6, col: 3}}, fieldIds: ["date"], refreshPolicy: "manual"}, definition,
      })).status).toBe("committed");
      const fields = s.snapshot().workbook.pivotEditor("pivot-2")?.retained?.fields;
      expect(fields).toHaveLength(1);
      expect(fields?.[0]).toMatchObject({id: "date", sourceColumn: 3, kind: "date", displayFormat: "m/d/yy"});
      expect(s.snapshot().workbook.cells(sheetId, {start: {row: 10, col: 6}, end: {row: 12, col: 7}})).toHaveLength(6);
      expect(s.snapshot().workbook.cell(sheetId, {row: 11, col: 6})?.format?.displayFormat).toBe("m/d/yy");
      expect(getWorkbookCellReadModel(s.snapshot(), {row: 11, col: 6}).display.text).toBe(locale === "en-US" ? "1/2/2024" : "02/01/2024");
    } finally {s.dispose();}
  }
});


it("display cache stays correct across General, date, and date-time format changes", () => {
  __resetDisplayCacheForTests();
  const cell = {input: "45293.25", value: {kind: "number" as const, value: 45293.25}};
  const general = formatCellDisplay(cell, "en-US");
  expect(general).toEqual({text: "45293.25"});
  expect(formatCellDisplay({...cell, format: {displayFormat: "m/d/yy"}}, "en-US")).toEqual({text: "1/2/2024"});
  expect(formatCellDisplay({...cell, format: {displayFormat: "yyyy-mm-dd h:mm"}}, "en-US")).toEqual({text: "2024-01-02 6:00"});
  expect(formatCellDisplay(cell, "en-US")).toBe(general);
});
