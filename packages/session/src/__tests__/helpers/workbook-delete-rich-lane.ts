import {expect} from "vitest";
import type {CellCommentThread} from "@msheet/core/types";
import {coordToLabel} from "@msheet/core/cell-address";
import {getCellBorderStyle} from "@msheet/core/borders";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {createPivotRangeSource} from "@msheet/pivot";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession} from "../../runtime";
const SOURCE_THREAD: CellCommentThread = {
  persons: [{
    id: "81111111-1111-4111-8111-111111111111",
    displayName: "Lane Reviewer",
  }],
  comments: [{
    id: "82222222-2222-4222-8222-222222222222",
    personId: "81111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-22T15:00:00.000Z",
    text: "Move this lane bundle",
  }],
};

const DELETED_THREAD: CellCommentThread = {
  persons: [{
    id: "83333333-3333-4333-8333-333333333333",
    displayName: "Deleted Reviewer",
  }],
  comments: [{
    id: "84444444-4444-4444-8444-444444444444",
    personId: "83333333-3333-4333-8333-333333333333",
    createdAt: "2026-08-22T15:05:00.000Z",
    text: "Delete this band",
  }],
};

const SOURCE_BORDER = {
  color: "#2563eb",
  lineStyle: "dashed" as const,
  width: 2,
};

const DELETED_BORDER = {
  color: "#dc2626",
  lineStyle: "double" as const,
  width: 3,
};

export async function createRichDeleteFixture(shift: "up" | "left") {
  let s = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
  const sheetId = "sheet-1", finalRange = {start: {row: 3, col: 3}, end: {row: 4, col: 4}};
  const sourceRange = shift === "up" ? {start: {row: 5, col: 3}, end: {row: 6, col: 4}} : {start: {row: 3, col: 5}, end: {row: 4, col: 6}};
  const lane = shift === "up" ? {start: finalRange.start, end: {row: 11, col: 4}} : {start: finalRange.start, end: {row: 4, col: 11}};
  const finalLane = shift === "up" ? {start: finalRange.start, end: {row: 9, col: 4}} : {start: finalRange.start, end: {row: 4, col: 9}};
  const edges = shift === "up" ? [{row: 10, col: 3}, {row: 11, col: 4}] : [{row: 3, col: 10}, {row: 4, col: 11}];
  const destinations = shift === "up" ? [{row: 8, col: 3}, {row: 9, col: 4}] : [{row: 3, col: 8}, {row: 4, col: 9}];
  try {
    await s.execute({kind: "sheet.rename", sheetId, name: "Grid"}); await s.createSheet("Audit"); const audit = s.snapshot().activeSheetId;
    const localFormula = `=${coordToLabel(sourceRange.start)}<>""`, formula = `=Grid!${coordToLabel(sourceRange.start)}`;
    expect(await s.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [
        {...finalRange.start, input: "DELETE ME"}, {row: 3, col: 4, input: "deleted peer"}, {row: 4, col: 3, input: "deleted tail"}, {...finalRange.end, input: "deleted corner"},
        {...sourceRange.start, input: "Metric"}, {row: sourceRange.start.row, col: sourceRange.end.col, input: "Amount"}, {row: sourceRange.end.row, col: sourceRange.start.col, input: "Tea"}, {...sourceRange.end, input: "=40+2", formulaMode: "canonical"},
        ...edges.map((coord, index) => ({...coord, input: `edge-${index + 1}`})),
      ]},
      {kind: "cells.format", sheetId, writes: [{...finalRange.start, format: {bgColor: "#fee2e2", bold: true}}, {...sourceRange.start, format: {align: "center", bgColor: "#dbeafe", bold: true}}, {...sourceRange.end, format: {displayFormat: "0.00", italic: true}}]},
      {kind: "cells.annotate", sheetId, writes: [{...finalRange.start, hyperlink: {kind: "external", target: "https://example.test/deleted"}, note: {author: "Grace", text: "Deleted band note"}, commentThread: DELETED_THREAD}, {...sourceRange.start, hyperlink: {kind: "external", target: "https://example.test/source"}, note: {author: "Ada", text: "Shifted lane note"}, commentThread: SOURCE_THREAD}]},
      {kind: "cells.borders", sheetId, writes: [{...sourceRange.start, side: "top", style: SOURCE_BORDER}, {...finalRange.start, side: "top", style: DELETED_BORDER}]},
      {kind: "conditionalFormat.create", sheetId, position: "first", definition: {ranges: [sourceRange], condition: {type: "formula", formula: localFormula}, format: {bold: true, textColor: "#1d4ed8"}}},
      {kind: "conditionalFormat.create", sheetId, position: "first", definition: {ranges: [finalRange], condition: {type: "text", operator: "contains", value: "DELETE"}, format: {textColor: "#dc2626"}}},
      {kind: "dataValidation.create", sheetId, definition: {ranges: [sourceRange], condition: {kind: "customFormula", formula: localFormula, formulaAnchor: sourceRange.start}, allowBlank: true, invalidBehavior: "allow"}},
      {kind: "dataValidation.create", sheetId, definition: {ranges: [finalRange], condition: {kind: "list", source: {kind: "literal", values: ["DELETE ME", "deleted peer", "deleted tail", "deleted corner"]}}, allowBlank: true, invalidBehavior: "allow"}},
      {kind: "name.setRange", sheetId, name: "ShiftedOwner", ...sourceRange}, {kind: "name.setRange", sheetId, name: "DeletedOwner", ...finalRange},
      {kind: "name.setFormula", sheetId: audit, name: "LaneFormulaOwner", refersTo: formula, baseCell: {row: 0, col: 0}},
      {kind: "cells.write", sheetId: audit, writes: [{row: 0, col: 0, input: formula}, {row: 1, col: 0, input: "=Grid!D4"}, {row: 5, col: 0, input: "lane jump"}, {row: 6, col: 0, input: "deleted jump"}, {row: 0, col: 7, input: "Label"}, {row: 0, col: 8, input: "Derived"}, {row: 1, col: 7, input: "row"}]},
      {kind: "cells.annotate", sheetId: audit, writes: [{row: 5, col: 0, hyperlink: {kind: "range", sheetId, range: sourceRange}}, {row: 6, col: 0, hyperlink: {kind: "range", sheetId, range: finalRange}}]},
      {kind: "conditionalFormat.create", sheetId: audit, definition: {ranges: [{start: {row: 3, col: 0}, end: {row: 3, col: 0}}], condition: {type: "formula", formula: `${formula}<>""`}, format: {bold: true}}},
      {kind: "dataValidation.create", sheetId: audit, definition: {ranges: [{start: {row: 4, col: 0}, end: {row: 4, col: 0}}], condition: {kind: "customFormula", formula: `${formula}<>""`, formulaAnchor: {row: 4, col: 0}}, allowBlank: true, invalidBehavior: "allow"}},
      {kind: "table.create", sheetId: audit, name: `Delete${shift === "up" ? "Up" : "Left"}Owners`, start: {row: 0, col: 7}, end: {row: 2, col: 8}, hasHeaders: true},
      {kind: "chart.create", definition: {sheetId: audit, name: `Delete ${shift} chart owner`, zIndex: 0, anchor: {cell: {row: 7, col: 7}, offsetX: 12, offsetY: 12, width: 360, height: 220}, chart: {type: "column", source: {kind: "range", orientation: "columns", sheetId, range: sourceRange}}}},
    ]})).toMatchObject({status: "committed"});
    const table = Object.values(s.snapshot().workbook.tables)[0];
    expect(await s.execute({kind: "table.setColumnFormula", tableId: table.id, columnId: table.columns[1].id, formula, overridePolicy: "replace"})).toMatchObject({status: "committed"});
    const pivotSourceId = `delete-${shift}-pivot-source`, document = JSON.parse(JSON.stringify(s.snapshot().workbook.document()));
    document.pivotSources[pivotSourceId] = createPivotRangeSource({id: pivotSourceId, sheetId, range: sourceRange});
    document.sheets[sheetId].protection = {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editableRanges: [
      {name: "Affected lane", ranges: [lane], access: {kind: "open"}}, {name: "Shifted inputs", ranges: [sourceRange], access: {kind: "open"}}, {name: "Deleted inputs", ranges: [finalRange], access: {kind: "open"}},
    ]};
    document.sheets[sheetId].printSettings = {...DEFAULT_WORKSHEET_PRINT_SETTINGS, printArea: [sourceRange, finalRange]};
    const loaded = loadWorkbookSession(document, {}, error => {throw error;});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    s.dispose(); s = loaded.session;
    expect(await s.execute({kind: "pivot.create", sheetId: audit, name: "PivotTable1", anchor: {row: 8, col: 0}, source: {kind: "existing", sourceId: pivotSourceId}, definition: {columnFieldIds: [], filters: [], rowFieldIds: [`${pivotSourceId}:field:1`], repeatItemLabels: false, measures: [{caption: "Sum of Amount", id: `${pivotSourceId}:sum`, sourceFieldId: `${pivotSourceId}:field:2`, summarizeBy: "sum"}]}})).toMatchObject({status: "committed"});
    await s.clearHistory(); s.select(sheetId, {activeCell: sourceRange.start, ranges: [sourceRange]}); s.copySelection(); s.select(sheetId, {activeCell: finalRange.start, ranges: [finalRange]});
    const before = s.snapshot(), originalSheet = before.workbook.sheet(sheetId);
    const sourceCf = originalSheet.conditionalFormats!.find(rule => rule.condition.type === "formula")!.id, deletedCf = originalSheet.conditionalFormats!.find(rule => rule.condition.type === "text")!.id;
    const sourceDv = originalSheet.dataValidationRules!.find(rule => rule.condition.kind === "customFormula")!.id, deletedDv = originalSheet.dataValidationRules!.find(rule => rule.condition.kind === "list")!.id;
    return {s, shift, sheetId, audit, finalRange, sourceRange, finalLane, edges, destinations, table, pivotSourceId, before, sourceCf, deletedCf, sourceDv, deletedDv};
  } catch (error) {s.dispose(); throw error;}
}
export type RichDeleteFixture = Awaited<ReturnType<typeof createRichDeleteFixture>>;
export function expectRichDeleteSuccess(f: RichDeleteFixture, session: WorkbookSession = f.s) {
  const {sheetId, audit, finalRange, sourceRange, finalLane, edges, destinations, table, pivotSourceId, before, sourceCf, deletedCf, sourceDv, deletedDv} = f;
  const s = session;
    const w = s.snapshot().workbook, sheet = w.sheet(sheetId), names = Object.values(w.namedRanges);
    expect(w.cell(sheetId, finalRange.start)).toMatchObject({input: "Metric", format: {align: "center", bgColor: "#dbeafe", bold: true}, hyperlink: {kind: "external", target: "https://example.test/source"}, note: {author: "Ada", text: "Shifted lane note"}, commentThread: SOURCE_THREAD});
    expect(w.cell(sheetId, finalRange.end)).toMatchObject({input: "=40+2", format: {displayFormat: "0.00", italic: true}});
    expect(w.cell(sheetId, sourceRange.start)).toBeUndefined();
    expect(getCellBorderStyle(sheet.borderEdges, 3, 3, "top")).toMatchObject(SOURCE_BORDER);
    expect(getCellBorderStyle(sheet.borderEdges, sourceRange.start.row, sourceRange.start.col, "top")).toBeUndefined();
    expect(sheet.conditionalFormats!.find(rule => rule.id === sourceCf)).toMatchObject({ranges: [finalRange], condition: {type: "formula", formula: '=D4<>""'}});
    expect(sheet.conditionalFormats!.some(rule => rule.id === deletedCf)).toBe(false);
    expect(sheet.dataValidationRules!.find(rule => rule.id === sourceDv)).toMatchObject({ranges: [finalRange], condition: {kind: "customFormula", formula: '=D4<>""', formulaAnchor: finalRange.start}});
    expect(sheet.dataValidationRules!.some(rule => rule.id === deletedDv)).toBe(false);
    expect(names.find(name => name.name === "ShiftedOwner")).toMatchObject({sheetId, ...finalRange});
    expect(names.find(name => name.name === "DeletedOwner")).toMatchObject({referenceError: "#REF!"});
    expect(names.find(name => name.name === "LaneFormulaOwner")).toMatchObject({refersTo: "=Grid!D4"});
    expect(w.cell(audit, {row: 0, col: 0})?.input).toBe("=Grid!D4"); expect(w.cell(audit, {row: 1, col: 0})?.input).toBe("=#REF!");
    expect(w.sheet(audit).conditionalFormats![0].id).toBe(before.workbook.sheet(audit).conditionalFormats![0].id);
    expect(w.sheet(audit).dataValidationRules![0].id).toBe(before.workbook.sheet(audit).dataValidationRules![0].id);
    expect(Object.keys(w.document().pivotTables)).toEqual(Object.keys(before.workbook.document().pivotTables));
    expect(w.objects(audit).map(object => object.id)).toEqual(before.workbook.objects(audit).map(object => object.id));
    expect(w.sheet(audit).conditionalFormats![0].condition).toEqual({type: "formula", formula: '=Grid!D4<>""'});
    expect(w.sheet(audit).dataValidationRules![0].condition).toMatchObject({kind: "customFormula", formula: '=Grid!D4<>""'});
    expect(w.tables[table.id].columns[1].calculatedFormula).toBe("=Grid!D4");
    expect(w.document().pivotSources[pivotSourceId]).toMatchObject({kind: "range", sheetId, range: finalRange});
    expect(Object.values(w.document().pivotTables)[0]).toMatchObject({sheetId: audit, sourceId: pivotSourceId});
    expect(w.objects(audit).find(object => object.kind === "chart")).toMatchObject({kind: "chart", sheetId: audit, chart: {source: {sheetId, range: finalRange}}});
    expect(w.cell(audit, {row: 5, col: 0})?.hyperlink).toMatchObject({kind: "range", sheetId, range: finalRange}); expect(w.cell(audit, {row: 6, col: 0})?.hyperlink).toBeUndefined();
    expect(sheet.protection?.editableRanges).toEqual(expect.arrayContaining([{name: "Affected lane", ranges: [finalLane], access: {kind: "open"}}, {name: "Shifted inputs", ranges: [finalRange], access: {kind: "open"}}]));
    expect(sheet.protection?.editableRanges?.some(range => range.name === "Deleted inputs")).toBe(false);
    expect(sheet.printSettings?.printArea).toEqual([finalRange]);
    destinations.forEach((coord, index) => expect(w.cell(sheetId, coord)?.input).toBe(`edge-${index + 1}`)); edges.forEach(coord => expect(w.cell(sheetId, coord)).toBeUndefined());
}
