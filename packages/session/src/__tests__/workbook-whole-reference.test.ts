import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {expect, it} from "vitest";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {getWorkbookNamedRangeManagerReadModel} from "../workbook-named-range-manager";
import {getWorkbookChartPanelReadModel} from "../workbook-chart-panel-read-model";
import {getWorkbookNameBoxReadModel} from "../workbook-name-box";
import {resolveWorkbookReferenceInput} from "../workbook-reference-input";
import {resolveWorkbookChartReferenceInput} from "../workbook-chart-reference-input";
import {resolveWorkbookTablePanelResize} from "../workbook-table-panel";
import {createWorkbookPivotInsertion} from "../workbook-pivot-insertion";
import {getWorkbookPivotEditorReadModel} from "../workbook-pivot-editor";
import {getWorkbookHyperlinkReadModel, getWorkbookHyperlinkDestination} from "../workbook-hyperlink";
import {parseCellRangeText, parseRuleRangeText} from "../conditional-format-ranges";

const sheetId = "sheet-1", scope = {kind: "workbook" as const}, key = getNamedRangeStorageKey("Data");
const column = {start: {row: 0, col: 2}, end: {row: 9, col: 2}, whole: "columns" as const};
const create = () => createWorkbookSession({rows: 10, cols: 30, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
const define = (session: ReturnType<typeof create>, reference = "='Sheet1'!$C:$C") =>
  session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Data", scope, reference});

it("defaults whole column, row and sheet names to absolute axis formulas and keeps finite defaults", () => {
  const session = create();
  try {
    for (const [input, expected] of [["C:C", "='Sheet1'!$C:$C"], ["5:5", "='Sheet1'!$5:$5"],
      ["1:1048576", "='Sheet1'!$1:$1048576"], ["C2:C4", "='Sheet1'!$C$2:$C$4"]]) {
      expect(session.goTo(input).ok).toBe(true);
      expect(getWorkbookNamedRangeManagerReadModel(session.snapshot()).selectionReference).toBe(expected);
    }
  } finally {session.dispose();}
});

it.each([
  ["='Sheet1'!$C:$C", "='Sheet1'!$C:$C", "columns", 1],
  ["$C:$C", "='Sheet1'!$C:$C", "columns", 1], ["Sheet1!$C:$C", "='Sheet1'!$C:$C", "columns", 1],
  ["=$C:$C", "='Sheet1'!$C:$C", "columns", 1], ["C:C", "='Sheet1'!$C:$C", "columns", 1],
  ["$5:$5", "='Sheet1'!$5:$5", "rows", 7], ["5:5", "='Sheet1'!$5:$5", "rows", 7],
  ["=$C$1:$C$1048576", "='Sheet1'!$C:$C", "columns", 1],
  ["$C$1:$C$1048576", "='Sheet1'!$C:$C", "columns", 1],
  ["$1:$1048576", "='Sheet1'!$1:$1048576", "sheet", null],
] as const)("stores %s as a qualified formula-backed name authored at E7", async (input, expected, whole, sum) => {
  const session = create();
  try {
    expect(await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 2, input: "1"}, {row: 0, col: 3, input: "100"}, {row: 4, col: 0, input: "7"},
    ]})).toMatchObject({status: "committed"});
    session.goTo("E7");
    expect(await define(session, input)).toEqual({ok: true, id: key});
    expect(Object.keys(session.snapshot().workbook.namedRanges)).toEqual([key]);
    expect(session.snapshot().workbook.namedRanges[key]).toMatchObject({name: "Data", sheetId, refersTo: expected,
      start: {row: 6, col: 4}, end: {row: 6, col: 4}, baseCell: {row: 6, col: 4}});
    const model = getWorkbookNamedRangeManagerReadModel(session.snapshot());
    expect(model.items).toHaveLength(1);
    expect(model.items[0].reference).toBe(expected);
    session.goTo("A1");
    expect(session.goTo("Data")).toMatchObject({ok: true, whole});
    expect(session.snapshot().selection).toEqual(whole === "columns" ? {activeCell: {row: 0, col: 2}, ranges: [column]}
      : whole === "rows" ? {activeCell: {row: 4, col: 0}, ranges: [{start: {row: 4, col: 0}, end: {row: 4, col: 29}, whole: "rows"}]}
        : {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 9, col: 29}, whole: "sheet"}]});
    expect(await session.createTableFromReference("Data", false)).toEqual({ok: false, code: "wholeAxisUnsupported"});
    expect(Object.keys(session.snapshot().workbook.tables)).toEqual([]);
    if (sum !== null) {
      expect(await session.execute({kind: "cells.write", sheetId, writes: [{row: 6, col: 5, input: "=SUM(Data)"}]})).toMatchObject({status: "committed"});
      expect(session.snapshot().workbook.cell(sheetId, {row: 6, col: 5})?.value).toEqual({kind: "number", value: sum});
    }
  } finally {session.dispose();}
});

it.each([["AE:AE", "='Sheet1'!$AE:$AE"], ["=AE:AE", "='Sheet1'!AE:AE"]])(
  "creates and updates the valid beyond-grid whole name %s without enabling navigation", async (reference, expected) => {
    const session = create();
    try {
      session.goTo("E7");
      expect(await define(session, reference)).toEqual({ok: true, id: key});
      expect(session.snapshot().workbook.namedRanges[key].refersTo).toBe(expected);
      session.goTo("A1");
      const before = session.snapshot().selection;
      expect(session.goTo("Data")).toEqual({ok: false, code: "invalidReference"});
      expect(session.snapshot().selection).toEqual(before);
      expect(await session.dispatchNamedRangeCommand({kind: "updateNamedRange", id: key, name: "Data", scope, reference: "C:C"})).toEqual({ok: true, id: key});
      expect(await session.dispatchNamedRangeCommand({kind: "updateNamedRange", id: key, name: "Data", scope, reference})).toEqual({ok: true, id: key});
      expect(Object.keys(session.snapshot().workbook.namedRanges)).toEqual([key]);
      expect(session.snapshot().workbook.namedRanges[key].refersTo).toBe(expected);
    } finally {session.dispose();}
  });

it("commits the selection default losslessly and rewrites inserted and deleted named columns", async () => {
  const session = create();
  try {
    session.goTo("C:C");
    const reference = getWorkbookNamedRangeManagerReadModel(session.snapshot()).selectionReference;
    expect(await define(session, reference)).toEqual({ok: true, id: key});
    expect(session.snapshot().workbook.namedRanges[key]).toMatchObject({refersTo: "='Sheet1'!$C:$C",
      start: {row: 0, col: 2}, end: {row: 0, col: 2}});
    expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "insert", index: 0, count: 1})).status).toBe("committed");
    expect(getWorkbookNamedRangeManagerReadModel(session.snapshot()).items).toHaveLength(1);
    expect(getWorkbookNamedRangeManagerReadModel(session.snapshot()).items[0].reference).toBe("='Sheet1'!$D:$D");
    expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "delete", index: 3, count: 1})).status).toBe("committed");
    expect(getWorkbookNamedRangeManagerReadModel(session.snapshot()).items[0].reference).toBe("=#REF!");
  } finally {session.dispose();}
});

it("selects formula-backed whole names through Go To and Name Box and keeps the name in history", async () => {
  const session = create();
  try {
    expect(await define(session)).toEqual({ok: true, id: key});
    expect(session.goTo("Data")).toMatchObject({ok: true, range: column, whole: "columns"});
    expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 2}, ranges: [column]});
    expect(session.snapshot().recentGoToTargets).toEqual(["Data"]);
    expect(getWorkbookNameBoxReadModel(session.snapshot()).label).toBe("Data");
    session.goTo("A1");
    expect(await session.commitNameBoxValue("Data")).toEqual({ok: true, mode: "goTo"});
    expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 2}, ranges: [column]});
    expect(session.snapshot().recentGoToTargets).toEqual(["Data", "A1"]);
  } finally {session.dispose();}
});

it.each([
  ["1:1048576", {start: {row: 0, col: 0}, end: {row: 9, col: 29}, whole: "sheet"}],
  ["A:XFD", {start: {row: 0, col: 0}, end: {row: 9, col: 29}, whole: "sheet"}],
  ["$3:$5", {start: {row: 2, col: 0}, end: {row: 4, col: 29}, whole: "rows"}],
  ["C:E", {start: {row: 0, col: 2}, end: {row: 9, col: 4}, whole: "columns"}],
  ["C1:C1048576", column],
])("selects full axes for %s on a small grid", (input, expected) => {
  const session = create();
  try {
    expect(session.goTo(input).ok).toBe(true);
    expect(session.snapshot().selection.ranges).toEqual([expected]);
  } finally {session.dispose();}
});

it("keeps partial out-of-grid references invalid, including named rectangles", async () => {
  const session = create();
  try {
    expect((await session.execute({kind: "name.setFormula", name: "Outside", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=$C$1:$C$11"})).status).toBe("committed");
    for (const input of ["C1:C11", "1:11", "A:AE", "Outside", "1:1048577", "A:XFE", "0:5"])
      expect(resolveWorkbookReferenceInput(session.snapshot().workbook, sheetId, input)).toEqual({ok: false, code: "invalidReference"});
  } finally {session.dispose();}
});

it("rejects typed and named whole table ranges without creating or resizing a table", async () => {
  const session = create();
  try {
    expect(await define(session)).toEqual({ok: true, id: key});
    const before = session.snapshot();
    for (const reference of ["C:C", "Data"])
      expect(await session.createTableFromReference(reference, false)).toEqual({ok: false, code: "wholeAxisUnsupported"});
    expect(Object.keys(session.snapshot().workbook.tables)).toEqual([]);
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
    expect((await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 2}, end: {row: 2, col: 2}})).status).toBe("committed");
    const tables = Object.keys(session.snapshot().workbook.tables);
    expect(tables).toHaveLength(1);
    const tableState = session.snapshot();
    for (const reference of ["C:C", "Data"])
      expect(resolveWorkbookTablePanelResize(tableState, tables[0], reference)).toEqual({ok: false, code: "wholeAxisUnsupported"});
    expect(session.snapshot()).toBe(tableState);
  } finally {session.dispose();}
});

it("rejects whole chart source, vector and cell references including named and split areas", async () => {
  const session = create();
  try {
    expect(await define(session)).toEqual({ok: true, id: key});
    expect((await session.execute({kind: "name.setFormula", name: "Split", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=(Sheet1!$A$1,Sheet1!$C:$C)"})).status).toBe("committed");
    for (const role of ["source", "vector", "cell"] as const) for (const input of ["Sheet1!C:C", "Data", "A1,C:C", "Split"])
      expect(resolveWorkbookChartReferenceInput(session.snapshot().workbook, sheetId, input, role)).toEqual({ok: false, code: "wholeAxisUnsupported"});
  } finally {session.dispose();}
});

it("rejects whole pivot insertion sources and destinations and existing report source and placement edits", async () => {
  const session = create();
  try {
    expect(await session.pasteText("Region\tAmount\nEast\t10\nWest\t20")).toMatchObject({status: "committed"});
    session.goTo("A1:B3");
    expect(await define(session)).toEqual({ok: true, id: key});
    const insertion = createWorkbookPivotInsertion(session), before = session.snapshot();
    try {
      for (const source of ["A:D", "Data"])
        expect(await insertion.submit({name: "Report", source, initialFieldPlacement: "empty", destination: {kind: "newSheet", name: "Pivot"}}))
          .toMatchObject({status: "rejected", code: "wholeAxisUnsupported"});
      for (const anchor of ["C:C", "Data"])
        expect(await insertion.submit({name: "Report", initialFieldPlacement: "empty", destination: {kind: "existingSheet", sheetId, anchor}}))
          .toMatchObject({status: "rejected", code: "wholeAxisUnsupported"});
      expect(session.snapshot().workbook.pivotReports()).toHaveLength(0);
      expect(session.snapshot().workbook).toBe(before.workbook);
      expect(session.snapshot().history).toEqual(before.history);
      expect(await insertion.submit({name: "Report", initialFieldPlacement: "empty", destination: {kind: "existingSheet", sheetId, anchor: "F1"}}))
        .toMatchObject({status: "committed"});
    } finally {insertion.dispose();}
    const model = getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
    expect(session.snapshot().workbook.pivotReports()).toHaveLength(1);
    const captured = session.snapshot();
    expect(await session.execute({...model.sourceSettings.target!, edit: {kind: "range", sheetId, range: "A:D"}}))
      .toMatchObject({status: "rejected", code: "wholeAxisUnsupported"});
    for (const target of [model.placement.target!, {...model.duplicateTarget!, name: "Copy"}])
      expect(await session.execute({...target, destinationSheetId: sheetId, anchor: "C:C"})).toMatchObject({status: "rejected", code: "wholeAxisUnsupported"});
    expect(session.snapshot().workbook).toBe(captured.workbook);
    expect(session.snapshot().history).toEqual(captured.history);
    expect(session.snapshot().workbook.pivotReports()).toHaveLength(1);
  } finally {session.dispose();}
});

it("accepts whole rule targets while DV list sources remain finite", () => {
  expect(parseRuleRangeText("$C:$C", ",")).toEqual([{start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}]);
  expect(parseCellRangeText("C:C", {rows: 10, cols: 30})).toBeNull();
});

it("rejects stored hyperlink rectangles but follows lossless formula whole targets", async () => {
  const session = create();
  try {
    const draft = {targetKind: "range" as const, targetText: "C:C", sheetId, displayText: "Columns", tooltip: ""};
    expect(getWorkbookHyperlinkReadModel(session.snapshot(), draft)).toMatchObject({errorCode: "wholeAxisUnsupported", command: null});
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: '=HYPERLINK("#Sheet1!C:C","Columns")'}]})).status).toBe("committed");
    expect(getWorkbookHyperlinkDestination(session.snapshot())).toEqual({ok: true, kind: "internal", sheetId,
      selection: {activeCell: {row: 0, col: 2}, ranges: [column]}});
  } finally {session.dispose();}
});


it("stores a whole named hyperlink by identity and follows both unscoped and scoped targets", async () => {
  const session = create();
  try {
    expect(await define(session)).toEqual({ok: true, id: key});
    const model = getWorkbookHyperlinkReadModel(session.snapshot(), {targetKind: "namedRange", targetText: "Data", sheetId,
      displayText: "Columns", tooltip: ""});
    expect(model.namedRangeNames).toEqual(["Data"]);
    expect(model.errorCode).toBeNull();
    expect(await session.execute(model.command!)).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.hyperlink).toEqual({kind: "namedRange", name: "Data", display: "Columns"});
    expect(getWorkbookHyperlinkDestination(session.snapshot())).toEqual({ok: true, kind: "internal", sheetId,
      selection: {activeCell: {row: 0, col: 2}, ranges: [column]}});
    expect(await session.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0,
      hyperlink: {kind: "namedRange", name: "Data", scope}}]})).toMatchObject({status: "committed"});
    expect(getWorkbookHyperlinkDestination(session.snapshot())).toEqual({ok: true, kind: "internal", sheetId,
      selection: {activeCell: {row: 0, col: 2}, ranges: [column]}});
  } finally {session.dispose();}
});

it("resolves a formula-backed whole DV list without reading its placeholder cell", async () => {
  const session = create();
  try {
    expect(await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 1, col: 2, input: "Allowed"}, {row: 6, col: 4, input: "Wrong"},
    ]})).toMatchObject({status: "committed"});
    session.goTo("E7");
    expect(await define(session)).toEqual({ok: true, id: key});
    session.goTo("A1");
    expect(await session.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "list", source: {kind: "namedRange", name: "Data"}},
    }})).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.dataValidation(sheetId, {row: 0, col: 0})?.list).toEqual({values: ["Allowed"]});
    const before = session.snapshot().workbook;
    expect(await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Wrong"}]}))
      .toMatchObject({status: "rejected", code: "dataValidation", validation: [{allowedValues: ["Allowed"]}]});
    expect(session.snapshot().workbook).toBe(before);
    expect(await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Allowed"}]})).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.value).toBe("Allowed");
  } finally {session.dispose();}
});

it("defines a name from a whole Name Box selection without storing a clipped rectangle", async () => {
  const session = create();
  try {
    expect(session.goTo("C:C").ok).toBe(true);
    expect(await session.commitNameBoxValue("Data")).toEqual({ok: true, mode: "defineNamedRange"});
    expect(Object.keys(session.snapshot().workbook.namedRanges)).toEqual([key]);
    expect(session.snapshot().workbook.namedRanges[key]).toMatchObject({refersTo: "='Sheet1'!$C:$C",
      start: {row: 0, col: 2}, end: {row: 0, col: 2}});
    expect(getWorkbookNameBoxReadModel(session.snapshot()).label).toBe("Data");
  } finally {session.dispose();}
});


it("publishes a loud read error for a whole name retained by an identity-backed chart source", async () => {
  const session = create();
  try {
    expect(await define(session)).toEqual({ok: true, id: key});
    expect(await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {source: {kind: "namedRange", name: "Data", orientation: "columns"}},
    }})).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.objects(sheetId)).toHaveLength(1);
    const panel = getWorkbookChartPanelReadModel(session.snapshot(), "object-1")!;
    expect(panel.sourceNamedRangeName).toBe("Data");
    expect(panel.readErrors).toEqual(["Calculation limit exceeded: maxArrayCells"]);
    expect(panel.series).toHaveLength(0);
  } finally {session.dispose();}
});


it.each([
  ["='Sheet1'!$3:$5", {start: {row: 2, col: 0}, end: {row: 4, col: 29}, whole: "rows"}],
  ["='Sheet1'!$1:$1048576", {start: {row: 0, col: 0}, end: {row: 9, col: 29}, whole: "sheet"}],
  ["='Sheet1'!$A:$XFD", {start: {row: 0, col: 0}, end: {row: 9, col: 29}, whole: "sheet"}],
] as const)("resolves the named full-axis formula %s before grid clipping", async (reference, expected) => {
  const session = create();
  try {
    expect(await define(session, reference)).toEqual({ok: true, id: key});
    expect(session.goTo("Data").ok).toBe(true);
    expect(session.snapshot().selection.ranges).toEqual([expected]);
  } finally {session.dispose();}
});

it("saves an opted-in absolute whole header pick as a formula-backed axis name", async () => {
  const session = create();
  try {
    session.goTo("E7");
    expect(session.beginReferencePick({targetId: "named-range-reference", mode: "range", allowMultiple: false,
      sheetPolicy: "any", ownerSheetId: sheetId, style: "absolute", axes: "whole"})).toBe(true);
    session.select(sheetId, {activeCell: {row: 0, col: 2}, ranges: [column]});
    const picked = session.commitReferencePick();
    expect(picked).toMatchObject({status: "committed", value: "='Sheet1'!$C:$C"});
    if (picked.status !== "committed") throw Error("Expected committed pick");
    expect(await define(session, picked.value)).toEqual({ok: true, id: key});
    expect(Object.keys(session.snapshot().workbook.namedRanges)).toEqual([key]);
    expect(session.snapshot().workbook.namedRanges[key]).toMatchObject({refersTo: "='Sheet1'!$C:$C", baseCell: {row: 6, col: 4}});
  } finally {session.dispose();}
});

it("selects a qualified whole name on its target sheet with target dimensions and name history", async () => {
  const seed = create();
  await seed.createSheet("Other");
  const document = seed.snapshot().workbook.document();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets,
    "sheet-2": {...document.sheets["sheet-2"], gridRows: 17, gridCols: 8}}}, {}, error => {throw error;});
  seed.dispose();
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  try {
    expect(await define(session, "='Other'!$C:$C")).toEqual({ok: true, id: key});
    const expected = {activeCell: {row: 0, col: 2}, ranges: [{start: {row: 0, col: 2}, end: {row: 16, col: 2}, whole: "columns"}]};
    session.activateSheet(sheetId);
    expect(session.goTo("Data")).toMatchObject({ok: true, sheetId: "sheet-2", whole: "columns"});
    expect(session.snapshot().selection).toEqual(expected);
    expect(session.snapshot().activeSheetId).toBe("sheet-2");
    expect(session.snapshot().recentGoToTargets).toEqual(["Data"]);
    session.activateSheet(sheetId);
    expect(await session.commitNameBoxValue("Data")).toEqual({ok: true, mode: "goTo"});
    expect(session.snapshot().activeSheetId).toBe("sheet-2");
    expect(session.snapshot().selection).toEqual(expected);
    expect(session.snapshot().recentGoToTargets).toEqual(["Data"]);
  } finally {session.dispose();}
});

it("updates a local whole name from another sheet retaining scope and authoring context through undo redo", async () => {
  const session = create(), local = {kind: "worksheet" as const, sheetId}, localKey = getNamedRangeStorageKey("Data", local);
  try {
    expect(await session.dispatchNamedRangeCommand({kind: "createNamedRange", name: "Data", scope: local, reference: "C:C"})).toEqual({ok: true, id: localKey});
    expect(await session.createSheet("Other")).toMatchObject({status: "committed"});
    session.goTo("D5");
    const before = session.snapshot().workbook.document();
    expect(await session.dispatchNamedRangeCommand({kind: "updateNamedRange", id: localKey, name: "Data", scope: local, reference: "D:D"})).toEqual({ok: true, id: localKey});
    expect(Object.keys(session.snapshot().workbook.namedRanges)).toEqual([localKey]);
    expect(session.snapshot().workbook.namedRanges[localKey]).toMatchObject({scope: local, sheetId, baseCell: {row: 0, col: 0},
      refersTo: "='Other'!$D:$D", start: {row: 0, col: 0}, end: {row: 0, col: 0}});
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});

it("clips imported range hyperlinks to whole selections before session navigation", async () => {
  const session = create();
  try {
    expect(await session.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0,
      hyperlink: {kind: "range", sheetId, range: {start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}}}]})).toMatchObject({status: "committed"});
    const target = getWorkbookHyperlinkDestination(session.snapshot());
    expect(target).toEqual({ok: true, kind: "internal", sheetId, selection: {activeCell: {row: 0, col: 2}, ranges: [column]}});
    if (!target.ok || target.kind !== "internal") throw Error("Expected internal target");
    expect(() => session.select(target.sheetId, target.selection)).not.toThrow();
    expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 2}, ranges: [column]});
  } finally {session.dispose();}
});

it("qualifies an explicit relative whole formula while retaining its relative evaluation", async () => {
  const session = create();
  try {
    expect(await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "1"}, {row: 0, col: 3, input: "100"}]})).toMatchObject({status: "committed"});
    session.goTo("E7");
    expect(await define(session, "=C:C")).toEqual({ok: true, id: key});
    expect(Object.keys(session.snapshot().workbook.namedRanges)).toEqual([key]);
    expect(session.snapshot().workbook.namedRanges[key]).toMatchObject({refersTo: "='Sheet1'!C:C", baseCell: {row: 6, col: 4}});
    expect(await session.execute({kind: "cells.write", sheetId, writes: [{row: 6, col: 5, input: "=SUM(Data)"}]})).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.cell(sheetId, {row: 6, col: 5})?.value).toEqual({kind: "number", value: 100});
  } finally {session.dispose();}
});
