import { expect, it } from "vitest";
import { copySheetPivotCapture } from "../features/sheet-copy-pivot-capture";
import { decodeDocumentPivotSnapshot } from "../features/document-pivot-snapshot";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const input = () => ({source: {id: "source", kind: "range", revision: 2, refreshPolicy: "manual", sheetId: "s",
  range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"]},
  sheetId: "s", headerRow: 0, dataRange: {start: {row: 1, col: 0}, end: {row: 2, col: 0}},
  fields: [{id: "amount", name: "Amount", kind: "number", sourceColumn: 0}],
  records: [{amount: {kind: "number", value: 3}}, {amount: {kind: "number", value: 4}}], sourceRows: [1, 2]});
const destination = {sourceId: "new-source", sheetId: "copy", fields: {amount: "new-amount"}, tables: {t: "new-t"}};

it("copies retained records and schema together without changing captured values or revisions", () => {
  const capture = decodeDocumentPivotSnapshot(input(), budget());
  const copied = copySheetPivotCapture(capture, destination, budget());
  expect(copied).toMatchObject({source: {id: "new-source", sheetId: "copy", revision: 2, refreshPolicy: "manual", fieldIds: ["new-amount"]},
    sheetId: "copy", fields: [{id: "new-amount", name: "Amount", sourceColumn: 0}],
    records: [{"new-amount": {kind: "number", value: 3}}, {"new-amount": {kind: "number", value: 4}}], sourceRows: [1, 2]});
  expect(decodeDocumentPivotSnapshot(JSON.parse(JSON.stringify(copied)), budget())).toEqual(copied);
  expect(capture.records[0]).toEqual({amount: {kind: "number", value: 3}});
  expect(Object.isFrozen(copied.records[0])).toBe(true);
});

it("preserves retired table provenance and empty region captures", () => {
  for (const tableId of ["t", "retired"]) {
    const capture = decodeDocumentPivotSnapshot({...input(), source: {id: "source", kind: "table", revision: 2, refreshPolicy: "manual", tableId}}, budget());
    const copied = copySheetPivotCapture(capture, destination, budget());
    expect(copied.source).toMatchObject({tableId: tableId === "t" ? "new-t" : "retired"});
    expect(decodeDocumentPivotSnapshot(JSON.parse(JSON.stringify(copied)), budget())).toEqual(copied);
  }
  const capture = decodeDocumentPivotSnapshot({...input(), source: {id: "source", kind: "region", revision: 2, refreshPolicy: "manual", sheetId: "s",
    fields: [{id: "amount", name: "Amount", sourceColumn: 0}], headerRow: null, dataRange: null},
    fields: [{id: "amount", name: "Amount", kind: "blank", sourceColumn: 0}], headerRow: null, dataRange: null, records: [], sourceRows: []}, budget());
  const copied = copySheetPivotCapture(capture, destination, budget());
  expect(decodeDocumentPivotSnapshot(JSON.parse(JSON.stringify(copied)), budget())).toEqual(copied);
  expect(copied.records).toEqual([]);
});

it("rejects incomplete mappings and resource exhaustion without modifying the capture", () => {
  const capture = decodeDocumentPivotSnapshot(input(), budget()), before = JSON.stringify(capture);
  expect(() => copySheetPivotCapture(capture, {...destination, fields: {}}, budget())).toThrow("capture field");
  expect(() => copySheetPivotCapture(capture, destination,
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow("maxCellReads");
  expect(JSON.stringify(capture)).toBe(before);
});
