import {afterEach, describe, expect, it} from "vitest";
import {FULL_PRESET_FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookSession, type WorkbookSession} from "../workbook-session";
import {getWorkbookReferencePickReadModel} from "../workbook-reference-pick";
import {getWorkbookGoToReadModel, getWorkbookGoToTargetLabel} from "../workbook-go-to-read-model";

const id = "sheet-1";
const sessions: WorkbookSession[] = [];
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
function fixture(rows = 10) {
  const session = createWorkbookSession({rows, cols: 30, formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS}, error => {throw error;});
  sessions.push(session); return session;
}
const area = (top: number, left: number, bottom: number, right: number) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});
const projection = (session: WorkbookSession) => getWorkbookReferencePickReadModel(session.snapshot())?.projection;
function beginPick(session: WorkbookSession, mode: "formula" | "range" = "formula") {
  session.beginReferencePick({targetId: "cf-field", mode, ownerSheetId: id, sheetPolicy: "any", allowMultiple: true,
    ...(mode === "formula" ? {input: {value: "=SUM(", selectionStart: 5, selectionEnd: 5}} : {})});
}

it("extends whole column and row formula picks with headers and keyboard", async () => {
  const session = fixture(); session.beginEdit("=SUM(");
  await session.selectHeader(id, {kind: "column", index: 2});
  expect(session.snapshot().editing?.input).toBe("=SUM(C:C");
  await session.selectHeader(id, {kind: "column", index: 4}, true);
  expect(session.snapshot().editing?.input).toBe("=SUM(C:E");
  session.moveFormulaReference("right", true);
  expect(session.snapshot().editing?.input).toBe("=SUM(C:F");
  await session.selectHeader(id, {kind: "row", index: 4}, true);
  expect(session.snapshot().editing?.input).toBe("=SUM(5:5");
  await session.selectHeader(id, {kind: "row", index: 2}, true);
  expect(session.snapshot().editing?.input).toBe("=SUM(3:5");
});

it("picks the corner as all spreadsheet rows and keeps the formula edit open", async () => {
  const session = fixture(); session.beginEdit("=SUM("); const before = session.snapshot();
  await session.selectHeader(id, {kind: "all"});
  expect(session.snapshot().editing).toMatchObject({input: "=SUM(1:1048576", status: "editing", reference: {axis: "all"}});
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
});

it("does not substitute a matching defined name for a whole column pick", async () => {
  const session = fixture();
  expect((await session.execute({kind: "name.setRange", name: "Data", sheetId: id, ...area(0, 2, 9, 2)})).status).toBe("committed");
  expect(Object.keys(session.snapshot().workbook.namedRanges)).toHaveLength(1);
  session.beginEdit("=SUM("); await session.selectHeader(id, {kind: "column", index: 2});
  expect(session.snapshot().editing?.input).toBe("=SUM(C:C");
  session.cancelEdit(); beginPick(session); await session.selectHeader(id, {kind: "column", index: 2});
  expect(projection(session)?.reference).toBe("C:C");
});

it("does not substitute a structured reference for a whole table column pick", async () => {
  const session = fixture();
  expect((await session.execute({kind: "table.create", sheetId: id, name: "Sales", ...area(0, 2, 9, 2)})).status).toBe("committed");
  expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(1);
  session.beginEdit("=SUM("); await session.selectHeader(id, {kind: "column", index: 2});
  expect(session.snapshot().editing?.input).toBe("=SUM(C:C");
});

it("does not merge-expand row formula picks", async () => {
  const session = fixture();
  expect((await session.execute({kind: "cells.merge", sheetId: id, range: area(4, 1, 5, 1), mode: "all", coveredContent: "reject"})).status).toBe("committed");
  session.beginEdit("=SUM("); await session.selectHeader(id, {kind: "row", index: 4});
  expect(session.snapshot().editing?.input).toBe("=SUM(5:5");
});

it("projects dialog row formula picks from the merge-expanded live selection", async () => {
  const session = fixture();
  expect((await session.execute({kind: "cells.merge", sheetId: id, range: area(4, 1, 5, 1), mode: "all", coveredContent: "reject"})).status).toBe("committed");
  beginPick(session); const before = session.snapshot();
  await session.selectHeader(id, {kind: "row", index: 4});
  expect(session.snapshot().selection.ranges).toEqual([{...area(4, 0, 5, 29), whole: "rows"}]);
  expect(projection(session)).toEqual({sheetId: id, ranges: [{...area(4, 0, 5, 29), whole: "rows"}], reference: "5:6", value: "=SUM(5:6", cursor: 8});
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
});

it("projects dialog column formula picks from the merge-expanded live selection", async () => {
  const session = fixture();
  expect((await session.execute({kind: "cells.merge", sheetId: id, range: area(1, 2, 1, 3), mode: "all", coveredContent: "reject"})).status).toBe("committed");
  beginPick(session); const before = session.snapshot();
  await session.selectHeader(id, {kind: "column", index: 2});
  expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 9, 3), whole: "columns"}]);
  expect(projection(session)).toEqual({sheetId: id, ranges: [{...area(0, 2, 9, 3), whole: "columns"}], reference: "C:D", value: "=SUM(C:D", cursor: 8});
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
});

it("includes hidden columns between whole header picks", async () => {
  const session = fixture();
  expect((await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 3, hidden: true}]})).status).toBe("committed");
  session.beginEdit("=SUM("); await session.selectHeader(id, {kind: "column", index: 2});
  await session.selectHeader(id, {kind: "column", index: 4}, true);
  expect(session.snapshot().editing?.input).toBe("=SUM(C:E");
});

it("keeps a dragged full-height block finite even at the spreadsheet row limit", async () => {
  const session = fixture(1048576); session.beginEdit("=SUM(");
  session.pickFormulaReference(id, {row: 0, col: 2});
  session.pickFormulaReference(id, {row: 1048575, col: 2}, true);
  expect(session.snapshot().editing?.input).toBe("=SUM(C1:C1048576");
  await session.selectHeader(id, {kind: "column", index: 2});
  expect(session.snapshot().editing?.input).toBe("=SUM(C:C");
});

it("projects a dialog full-height drag as whole at the spreadsheet row limit", async () => {
  const session = fixture(1048576); beginPick(session); const before = session.snapshot();
  await session.selectCell(id, {row: 0, col: 2});
  await session.selectCell(id, {row: 1048575, col: 2}, true);
  expect(session.snapshot().selection.ranges).toEqual([{...area(0, 2, 1048575, 2), whole: "columns"}]);
  expect(projection(session)).toEqual({sheetId: id, ranges: [{...area(0, 2, 1048575, 2), whole: "columns"}], reference: "C:C", value: "=SUM(C:C", cursor: 8});
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
});

it.each([ ["en-US", "C:C, E:E"], ["fr-FR", "C:C; E:E"] ] as const)("projects formula whole areas with the %s separator", async (locale, label) => {
  const session = fixture();
  if (locale === "fr-FR") expect((await session.execute({kind: "workbook.setSettings", settings: {locale}})).status).toBe("committed");
  beginPick(session); await session.selectHeader(id, {kind: "column", index: 2});
  expect(projection(session)).toEqual({sheetId: id, ranges: [{...area(0, 2, 9, 2), whole: "columns"}], reference: "C:C", value: "=SUM(C:C", cursor: 8});
  await session.selectHeader(id, {kind: "column", index: 4}, false, true);
  expect(projection(session)?.reference).toBe(label);
  expect(projection(session)?.ranges).toEqual([{...area(0, 2, 9, 2), whole: "columns"}, {...area(0, 4, 9, 4), whole: "columns"}]);
});

it("projects mixed whole and dragged formula areas independently", async () => {
  const session = fixture(); beginPick(session);
  await session.selectHeader(id, {kind: "column", index: 2});
  await session.selectCell(id, {row: 1, col: 4}, false, true);
  await session.selectCell(id, {row: 3, col: 4}, true);
  expect(projection(session)).toEqual({sheetId: id, ranges: [{...area(0, 2, 9, 2), whole: "columns"}, area(1, 4, 3, 4)], reference: "C:C, E2:E4", value: "=SUM(C:C, E2:E4", cursor: 15});
});

it("projects keyboard whole picks, the corner, and off-sheet whole formula picks", async () => {
  const session = fixture(); beginPick(session);
  await session.selectCell(id, {row: 4, col: 2}); session.selectEntire("columns");
  expect(projection(session)?.reference).toBe("C:C");
  await session.selectCell(id, {row: 4, col: 2}); session.selectEntire("rows");
  expect(projection(session)?.reference).toBe("5:5");
  await session.selectHeader(id, {kind: "all"});
  expect(projection(session)?.reference).toBe("1:1048576");
  expect((await session.createSheet("Sheet2")).status).toBe("committed");
  await session.selectHeader("sheet-2", {kind: "column", index: 2});
  expect(projection(session)?.reference).toBe("Sheet2!C:C");
});

it("finite range fields keep header picks finite", async () => {
  const session = fixture(); beginPick(session, "range");
  await session.selectHeader(id, {kind: "column", index: 2});
  expect(projection(session)).toEqual({sheetId: id, ranges: [area(0, 2, 9, 2)], reference: "C1:C10", value: "C1:C10", cursor: 6});
});

it.each([["fixed", "=$C$1:$C$10"], ["absolute", "='Sheet1'!$C$1:$C$10"]] as const)(
  "S2 %s range fields keep header picks finite without the whole flag", async (style, expected) => {
    const session = fixture();
    session.beginReferencePick({targetId: "finite-field", mode: "range", style, ownerSheetId: id, sheetPolicy: "owner", allowMultiple: false});
    await session.selectHeader(id, {kind: "column", index: 2});
    expect(projection(session)?.value).toBe(expected);
  });

it("S2 whole range fields project column, shifted column, row and corner picks", async () => {
  const session = fixture();
  session.beginReferencePick({targetId: "applyRange", mode: "range", axes: "whole", ownerSheetId: id, sheetPolicy: "owner", allowMultiple: true});
  await session.selectHeader(id, {kind: "column", index: 2});
  expect(projection(session)?.value).toBe("C:C");
  await session.selectHeader(id, {kind: "column", index: 4}, true);
  expect(projection(session)?.value).toBe("C:E");
  await session.selectHeader(id, {kind: "row", index: 4});
  expect(projection(session)?.value).toBe("5:5");
  await session.selectHeader(id, {kind: "all"});
  expect(projection(session)?.value).toBe("1:1048576");
  expect(session.commitReferencePick()).toMatchObject({status: "committed", value: "1:1048576", ranges: [area(0, 0, 9, 29)]});
});

it("S2 rejects the whole axes flag in formula mode without starting a pick", () => {
  const session = fixture();
  expect(() => session.beginReferencePick({targetId: "formula", mode: "formula", axes: "whole", ownerSheetId: id,
    sheetPolicy: "any", allowMultiple: true})).toThrow("Invalid reference pick.");
  expect(session.snapshot().referencePick).toBeNull();
});

it("commits a header-built whole formula that includes values after grid growth", async () => {
  const session = fixture(); session.beginEdit("=SUM(");
  await session.selectHeader(id, {kind: "column", index: 2}); session.insertEditText(")");
  expect((await session.commitEdit())?.status).toBe("committed");
  expect(session.snapshot().workbook.cell(id, {row: 0, col: 0})).toMatchObject({input: "=SUM(C:C)", value: {kind: "number", value: 0}});
  expect((await session.execute({kind: "sheet.ensureGrid", sheetId: id, rows: 20, cols: 30})).status).toBe("committed");
  expect((await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 14, col: 2, input: "17"}]})).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(id).rows).toBe(20);
  expect(session.snapshot().workbook.cell(id, {row: 0, col: 0})).toMatchObject({input: "=SUM(C:C)", value: {kind: "number", value: 17}});
});

it("uses compact Go To whole labels including the entire sheet", () => {
  const session = fixture();
  expect(session.goTo("$C:$E").ok).toBe(true);
  expect(session.goTo("$3:$5").ok).toBe(true);
  expect(getWorkbookGoToReadModel(session.snapshot()).recentTargets).toEqual(["3:5", "C:E"]);
  // Go To parses whole axes today; the target formatter also accepts a whole-sheet selection.
  expect(getWorkbookGoToTargetLabel(session.snapshot().workbook, id, "A1:AD10", {sheetId: id, range: area(0, 0, 9, 29), whole: "sheet"})).toBe("1:1048576");
  expect(getWorkbookGoToTargetLabel(session.snapshot().workbook, id, "Sheet1!C:C", {sheetId: id, range: area(0, 2, 9, 2), whole: "columns"})).toBe("Sheet1!C:C");
});

describe.each([
  {name: "column C", header: {kind: "column", index: 2}, range: {start: {row: 0, col: 2}, end: {row: 99, col: 2}}, wholeAxis: "columns", finite: "C1:C100", wholeLabel: "C:C"},
  {name: "row 5", header: {kind: "row", index: 4}, range: {start: {row: 4, col: 0}, end: {row: 4, col: 29}}, wholeAxis: "rows", finite: "A5:AD5", wholeLabel: "5:5"},
  {name: "corner", header: {kind: "all"}, range: {start: {row: 0, col: 0}, end: {row: 99, col: 29}}, wholeAxis: "sheet", finite: "A1:AD100", wholeLabel: "1:1048576"},
] as const)("$name", ({header, range, wholeAxis, finite, wholeLabel}) => {
  it.each([true, false])("committed range projection carries whole only with axes flag %s", async whole => {
    const session = fixture(100);
    session.beginReferencePick({targetId: "range-field", mode: "range", ownerSheetId: id, sheetPolicy: "any", allowMultiple: false,
      ...(whole ? {axes: "whole" as const} : {})});
    await session.selectHeader(id, header);
    const result = session.commitReferencePick();
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected committed header pick");
    expect(result.ranges).toEqual(whole ? [{...range, whole: wholeAxis}] : [range]);
    expect(result.reference).toBe(whole ? wholeLabel : finite);
    expect(result.value).toBe(whole ? wholeLabel : finite);
    expect(session.snapshot().referencePick).toBeNull();
  });
});
