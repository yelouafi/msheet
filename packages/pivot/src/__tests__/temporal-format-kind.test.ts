import {expect, it} from "vitest";
import {formatCellDisplayValue} from "@msheet/formula";
import {createPivotRangeSource, resolvePivotSource, computePivotResult, computePivotTabularLayout, materializePivotDateGroupings} from "../index";
import {numberBackend} from "@msheet/core/numeric";
import type {PivotDefinition} from "../types";

const source = createPivotRangeSource({id: "source", sheetId: "sheet", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["date"]});
function resolve(displayFormat: string | undefined) {
  return resolvePivotSource(source, {grid: {rows: 10, cols: 10}, hasSheet: () => true, getTable: () => undefined,
    getCellData: (_sheet, row) => row === 0 ? {input: "Date", value: "Date"} : {
      input: "2024-01-02", value: {kind: "number", value: 45293}, source: {kind: "temporal", temporalKind: "date"},
      ...(displayFormat ? {format: {displayFormat}} : {}),
    }});
}
it.each([[undefined, "number"], ["General", "number"], ["m/d/yy", "date"], ["h:mm", "time"], ["[h]:mm:ss", "number"], ["[h]:mm", "number"], ["m/d/yy h:mm", "date-time"]])(
  "pivot source classifies %s by format", (format, kind) => {
    const resolved = resolve(format);
    expect(resolved.fields).toEqual([{id: "date", name: "Date", sourceColumn: 0, kind, ...(format ? {displayFormat: format} : {})}]);
    expect(resolved.records).toEqual([{date: {kind: "number", value: 45293}}]);
  });
it.each(["en-US", "fr-FR"])("typed pivot date members display dates with and without day grouping in %s", locale => {
  for (const grouped of [false, true]) {
    const resolved = resolve("m/d/yy");
    const definition: PivotDefinition = {rowFieldIds: ["date"], columnFieldIds: [], filters: [],
      measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count"}],
      ...(grouped ? {dateGroupings: [{fieldId: "date", levels: ["day"]}]} : {})};
    const materialized = materializePivotDateGroupings(resolved, definition, numberBackend, locale);
    const result = computePivotResult({fields: resolved.fields, records: resolved.records, definition, locale});
    const layout = computePivotTabularLayout({fields: materialized.fields, definition: materialized.definition, result});
    const members = layout.cells.filter(cell => cell.role === "rowMember");
    expect(members).toHaveLength(1);
    expect(members[0].displayFormat).toBe(grouped ? undefined : "m/d/yy");
    expect(members.map(cell => formatCellDisplayValue({input: "", value: cell.value, source: cell.source, format: {displayFormat: cell.displayFormat}}, locale)))
      .toEqual([grouped ? "2024-01-02" : locale === "en-US" ? "1/2/2024" : "02/01/2024"]);
  }
});

it.each([["en-US", "date"], ["fr-FR", "date"], ["en-US", "manual"], ["fr-FR", "manual"]])("numeric %s %s grouped pivot members retain their specified date format", (locale, grouping) => {
  const fields = [{id: "date", name: "Date", sourceColumn: 0, kind: "date" as const, displayFormat: "yyyy-mm-dd",
    ...(grouping === "date" ? {dateGrouping: {sourceFieldId: "date", level: "day" as const}}
      : {manualGrouping: {sourceFieldId: "date", groups: [{id: "other", name: "Other dates"}]}})}];
  const definition: PivotDefinition = {rowFieldIds: ["date"], columnFieldIds: [], filters: [],
    measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count"}]};
  const result = computePivotResult({fields, records: [{date: {kind: "number", value: 45293}}], definition, locale});
  const layout = computePivotTabularLayout({fields, definition, result});
  const members = layout.cells.filter(cell => cell.role === "rowMember");
  expect(members).toHaveLength(1);
  expect(members[0]).toMatchObject({displayFormat: grouping === "manual" ? "yyyy-mm-dd" : "m/d/yy", value: {kind: "number", value: 45293}});
  expect(members[0].source).toBeUndefined();
  expect(formatCellDisplayValue({input: "", value: members[0].value, format: {displayFormat: members[0].displayFormat}}, locale))
    .toBe(grouping === "manual" ? "2024-01-02" : locale === "en-US" ? "1/2/2024" : "02/01/2024");
});

it("numeric time members in manual groups retain their time format", () => {
  const fields = [{id: "time", name: "Time", sourceColumn: 0, kind: "text" as const, displayFormat: "h:mm",
    manualGrouping: {sourceFieldId: "time", groups: [{id: "other", name: "Other times"}]}}];
  const definition: PivotDefinition = {rowFieldIds: ["time"], columnFieldIds: [], filters: [],
    measures: [{id: "count", sourceFieldId: "time", caption: "Count", summarizeBy: "count"}]};
  const result = computePivotResult({fields, records: [{time: {kind: "number", value: 0.5625}}], definition});
  const layout = computePivotTabularLayout({fields, definition, result});
  const members = layout.cells.filter(cell => cell.role === "rowMember");
  expect(members).toHaveLength(1);
  expect(members[0].displayFormat).toBe("h:mm");
  expect(formatCellDisplayValue({input: "", value: members[0].value, format: {displayFormat: members[0].displayFormat}}, "en-US")).toBe("13:30");
});


it.each([
  {kind: "date-time" as const, displayFormat: "yyyy-mm-dd h:mm", value: 45293.25, expectedFormat: "yyyy-mm-dd h:mm", text: "2024-01-02 6:00"},
  {kind: "date" as const, displayFormat: undefined, value: 45293, expectedFormat: "m/d/yy", text: "1/2/2024"},
])("manual numeric $kind members preserve the field format or use the regional fallback", ({kind, displayFormat, value, expectedFormat, text}) => {
  const fields = [{id: "date", name: "Date", sourceColumn: 0, kind, ...(displayFormat ? {displayFormat} : {}),
    manualGrouping: {sourceFieldId: "date", groups: [{id: "other", name: "Other dates"}]}}];
  const definition: PivotDefinition = {rowFieldIds: ["date"], columnFieldIds: [], filters: [],
    measures: [{id: "count", sourceFieldId: "date", caption: "Count", summarizeBy: "count"}]};
  const result = computePivotResult({fields, records: [{date: {kind: "number", value}}], definition});
  const layout = computePivotTabularLayout({fields, definition, result});
  const members = layout.cells.filter(cell => cell.role === "rowMember");
  expect(members).toHaveLength(1);
  expect(members[0]).toMatchObject({displayFormat: expectedFormat, value: {kind: "number", value}});
  expect(formatCellDisplayValue({input: "", value: members[0].value, format: {displayFormat: members[0].displayFormat}}, "en-US")).toBe(text);
});

it("manual elapsed numeric members retain numeric grouping presentation", () => {
  const fields = [{id: "duration", name: "Duration", sourceColumn: 0, kind: "number" as const, displayFormat: "[h]:mm:ss",
    manualGrouping: {sourceFieldId: "duration", groups: [{id: "other", name: "Other durations"}]}}];
  const definition: PivotDefinition = {rowFieldIds: ["duration"], columnFieldIds: [], filters: [],
    measures: [{id: "sum", sourceFieldId: "duration", caption: "Sum", summarizeBy: "sum"}]};
  const result = computePivotResult({fields, records: [{duration: {kind: "number", value: 1.25}}], definition});
  const layout = computePivotTabularLayout({fields, definition, result});
  const members = layout.cells.filter(cell => cell.role === "rowMember");
  expect(members).toHaveLength(1);
  expect(members[0].value).toEqual({kind: "number", value: 1.25});
  expect(members[0].displayFormat).toBeUndefined();
  expect(formatCellDisplayValue({input: "", value: members[0].value, format: {displayFormat: members[0].displayFormat}}, "en-US")).toBe("1.25");
});
