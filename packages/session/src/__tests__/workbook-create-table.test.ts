import { expect, it } from "vitest";
import { createSelection } from "@msheet/core/selection";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookCreateTableReadModel, prepareWorkbookTableCreation } from "../workbook-create-table";
import { resolveWorkbookReferenceInput } from "../workbook-reference-input";
const sheetId = "sheet-1";

it("derives dialog defaults and executes a captured creation command across navigation", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  expect(getWorkbookCreateTableReadModel(session.snapshot()).initialRangeLabel).toBe("=$A$1");
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Header"}, {row: 1, col: 0, input: "Value"}]});
  const model = getWorkbookCreateTableReadModel(session.snapshot());
  expect(model.initialRangeLabel).toBe("=$A$1:$A$2");
  const prepared = prepareWorkbookTableCreation(session.snapshot(), {reference: model.initialRangeLabel, hasHeaders: true});
  expect(prepared.ok).toBe(true);
  await session.createSheet("Other");
  if (!prepared.ok) throw new Error("Expected table command");
  expect((await session.execute(prepared.command)).status).toBe("committed");
  expect(Object.values(session.snapshot().workbook.tables)[0]).toMatchObject({sheetId, hasHeaders: true, range: model.range});
  await session.undo(); expect(session.snapshot().workbook.tables).toEqual({});
  await session.redo(); expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(1);
  session.dispose();
});

it("resolves qualified ranges, axes and names without collapsing multi-area references", async () => {
  const session = createWorkbookSession({rows: 10, cols: 8}, () => {});
  await session.createSheet("Bob's Data"); const other = session.snapshot().activeSheetId;
  await session.execute({kind: "name.setRange", sheetId: other, name: "InputData", start: {row: 1, col: 1}, end: {row: 3, col: 2}});
  expect((await session.execute({kind: "name.setFormula", sheetId, name: "TwoAreas", baseCell: {row: 0, col: 0}, refersTo: "=Sheet1!$A$1,Sheet1!$C$1"})).status).toBe("committed");
  const workbook = session.snapshot().workbook;
  expect(workbook.staticNamedReference(sheetId, "TwoAreas")).toMatchObject({status: "resolved", areas: [{sheetId}, {sheetId}]});
  expect(resolveWorkbookReferenceInput(workbook, sheetId, "='Bob''s Data'!$C$4:$B$2")).toEqual({ok: true, sheetId: other, range: {start: {row: 1, col: 1}, end: {row: 3, col: 2}}});
  expect(resolveWorkbookReferenceInput(workbook, sheetId, "'Bob''s Data' ! A1")).toMatchObject({ok: true, sheetId: other});
  expect(resolveWorkbookReferenceInput(workbook, sheetId, "InputData")).toMatchObject({ok: true, sheetId: other});
  expect(resolveWorkbookReferenceInput(workbook, sheetId, "C:A")).toMatchObject({ok: true, range: {start: {row: 0, col: 0}, end: {row: 9, col: 2}}});
  expect(resolveWorkbookReferenceInput(workbook, sheetId, "3:2")).toMatchObject({ok: true, range: {start: {row: 1, col: 0}, end: {row: 2, col: 7}}});
  for (const reference of ["A0", "A11", "A1:B2:C3", "A1,C1", "'broken!A1", "TwoAreas"])
    expect(resolveWorkbookReferenceInput(workbook, sheetId, reference).ok).toBe(false);
  expect(resolveWorkbookReferenceInput(workbook, sheetId, "Missing!A1")).toEqual({ok: false, code: "unknownSheet"});
  expect(resolveWorkbookReferenceInput(workbook, sheetId, "MissingName")).toEqual({ok: false, code: "unknownName"});
  expect(resolveWorkbookReferenceInput(workbook, sheetId, " = ")).toEqual({ok: false, code: "empty"});
  session.dispose();
});

it("handles explicit/disjoint defaults, editing, protection and read-limit failures", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const selection = {...createSelection({row: 3, col: 3}), ranges: [{start: {row: 3, col: 3}, end: {row: 1, col: 1}}]};
  session.select(sheetId, selection);
  expect(getWorkbookCreateTableReadModel(session.snapshot()).initialRangeLabel).toBe("=$B$2:$D$4");
  session.select(sheetId, {...selection, ranges: [...selection.ranges, {start: {row: 6, col: 6}, end: {row: 7, col: 7}}]});
  expect(getWorkbookCreateTableReadModel(session.snapshot()).initialRangeLabel).toBe("=$D$4");
  session.beginEdit("draft");
  expect(prepareWorkbookTableCreation(session.snapshot(), {reference: "A1:B2", hasHeaders: false})).toEqual({ok: false, code: "editingUnavailable"});
  session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  expect(prepareWorkbookTableCreation(session.snapshot(), {reference: "A1:B2", hasHeaders: false})).toEqual({ok: false, code: "worksheetProtected"});
  session.dispose();
  const limited = createWorkbookSession({rows: 10, cols: 10, calculationLimits: {maxCellReads: 1}}, () => {});
  expect(getWorkbookCreateTableReadModel(limited.snapshot())).toMatchObject({limitReached: true, enabled: false});
  limited.dispose();
});
