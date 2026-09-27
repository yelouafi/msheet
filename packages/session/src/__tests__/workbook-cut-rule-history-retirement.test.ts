import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, type WorkbookSessionCommand} from "../runtime";
const source = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
async function create(cross: boolean) {
  const s = createWorkbookSession({rows: 12, cols: 12}, error => {throw error;});
  await s.execute({kind: "sheet.rename", sheetId: source, name: "Inputs"}); await s.pasteText("10\t20\n30\t40");
  if (cross) await s.createSheet("Report"); return {s, target: s.snapshot().activeSheetId};
}
type Session = Awaited<ReturnType<typeof create>>["s"];
async function execute(s: Session, command: WorkbookSessionCommand) {expect(await s.execute(command)).toMatchObject({status: "committed"});}
async function cf(s: Session, cell: {row: number; col: number}, formula: string, format = {bold: true} as {bold?: boolean; bgColor?: string}) {
  await execute(s, {kind: "conditionalFormat.create", sheetId: source, definition: {ranges: [{start: cell, end: cell}], condition: {type: "formula", formula}, format}});
}
async function dv(s: Session, cell: {row: number; col: number}, formula: string) {
  await execute(s, {kind: "dataValidation.create", sheetId: source, definition: {ranges: [{start: cell, end: cell}], condition: {kind: "customFormula", formula, formulaAnchor: cell}, allowBlank: true, invalidBehavior: "warn"}});
}
function cut(s: Session, target: string, area = "A1:B2") {s.activateSheet(source); s.goTo(area); expect(s.cutSelection()).toMatchObject({status: "cut"}); s.activateSheet(target); s.goTo("D4");}
async function history(s: Session, before: ReturnType<Session["snapshot"]>) {
  const after = s.snapshot(); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1); expect(after.workbook.revision).toBe(before.workbook.revision + 1);
  await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().workbook.revision).toBe(after.workbook.revision + 1);
  await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().workbook.revision).toBe(after.workbook.revision + 2);
}
it.each([false, true])("rewrites original differently-cased qualified CF/DV formula ranges (cross-sheet: %s)", async cross => {
  const {s, target} = await create(cross);
  try {
    await cf(s, {row: 2, col: 7}, "=SUM('inputs'!A1:'INPUTS'!B2)>0"); await dv(s, {row: 2, col: 8}, "=SUM('INPUTS'!A1:'inputs'!B2)>0");
    cut(s, target); const before = s.snapshot(); expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    const formula = `=SUM(${cross ? "Report!" : ""}D4:E5)>0`;
    expect(s.snapshot().workbook.sheet(source).conditionalFormats![0].condition).toEqual({type: "formula", formula});
    expect(s.snapshot().workbook.sheet(source).dataValidationRules![0].condition).toMatchObject({kind: "customFormula", formula}); await history(s, before);
  } finally {s.dispose();}
});
it.each([false, true])("preserves original worksheet-scoped LocalRate in moved cell and rule formulas (cross-sheet: %s)", async cross => {
  const {s, target} = await create(cross);
  try {
    await execute(s, {kind: "sheet.rename", sheetId: source, name: "Input Data"});
    await execute(s, {kind: "cells.write", sheetId: source, writes: [{row: 8, col: 8, input: "7"}]});
    await execute(s, {kind: "name.setRange", name: "LocalRate", sheetId: source, start: {row: 8, col: 8}, scope: {kind: "worksheet", sheetId: source}});
    await execute(s, {kind: "cells.write", sheetId: source, writes: [{row: 0, col: 0, input: "=LocalRate"}]});
    await cf(s, {row: 0, col: 0}, "=LocalRate>0"); await dv(s, {row: 0, col: 0}, "=LocalRate>0");
    cut(s, target); const before = s.snapshot(); expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    const qualifier = cross ? "'Input Data'!" : "";
    expect(s.snapshot().workbook.cell(target, {row: 3, col: 3})).toMatchObject({input: `=${qualifier}LocalRate`, value: {kind: "number", value: 7}});
    expect(s.snapshot().workbook.sheet(target).conditionalFormats).toContainEqual(expect.objectContaining({ranges: [range(3, 3)], condition: {type: "formula", formula: `=${qualifier}LocalRate>0`}}));
    expect(s.snapshot().workbook.sheet(target).dataValidationRules).toContainEqual(expect.objectContaining({ranges: [range(3, 3)], condition: expect.objectContaining({kind: "customFormula", formula: `=${qualifier}LocalRate>0`})})); await history(s, before);
  } finally {s.dispose();}
});
it.each(["cell", "conditional-format", "data-validation"] as const)("preserves the original workbook-name binding across a destination shadow in %s", async owner => {
  const {s, target} = await create(true);
  try {
    await execute(s, {kind: "cells.clearAll", sheetId: source, ranges: [range(0, 0, 1, 1)]});
    await execute(s, {kind: "cells.write", sheetId: source, writes: [{row: 8, col: 0, input: "7"}]});
    await execute(s, {kind: "cells.write", sheetId: target, writes: [{row: 8, col: 0, input: "99"}]});
    await execute(s, {kind: "name.setRange", name: "Rate", sheetId: source, start: {row: 8, col: 0}, scope: {kind: "workbook"}});
    await execute(s, {kind: "name.setRange", name: "Rate", sheetId: target, start: {row: 8, col: 0}, scope: {kind: "worksheet", sheetId: target}});
    await execute(s, {kind: "cells.write", sheetId: source, writes: [{row: 0, col: 0, input: owner === "cell" ? "=Rate" : "1"}]});
    if (owner === "conditional-format") await cf(s, {row: 0, col: 0}, "=Rate>0");
    if (owner === "data-validation") await dv(s, {row: 0, col: 0}, "=Rate>0");
    cut(s, target, "A1"); const before = s.snapshot(); const publications: unknown[] = [];
    const unsubscribe = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) publications.push(snapshot.workbook);});
    try {expect(await s.pasteClipboard()).toMatchObject({status: "committed"});} finally {unsubscribe();}
    expect(new Set(publications).size).toBe(1);
    expect(s.snapshot().workbook.cell(source, {row: 0, col: 0})).toBeUndefined();
    if (owner === "cell") expect(s.snapshot().workbook.cell(target, {row: 3, col: 3})).toMatchObject({input: "=[0]!Rate", value: {kind: "number", value: 7}});
    else {
      const rule = owner === "conditional-format" ? s.snapshot().workbook.sheet(target).conditionalFormats![0] : s.snapshot().workbook.sheet(target).dataValidationRules![0];
      expect(rule.condition).toMatchObject({formula: "=[0]!Rate>0"}); expect(rule.ranges).toEqual([range(3, 3)]);
      expect(s.snapshot().workbook.cell(target, {row: 3, col: 3})?.input).toBe("1");
    }
    expect(s.snapshot().workbook.cell(source, {row: 8, col: 0})?.value).toEqual({kind: "number", value: 7});
    expect(s.snapshot().workbook.cell(target, {row: 8, col: 0})?.value).toEqual({kind: "number", value: 99});
    await history(s, before);
  } finally {s.dispose();}
});
it.each([false, true].flatMap(cross => (["conditional-format", "data-validation", "list"] as const).map(kind => ({cross, kind}))))("retargets original dependent $kind references (cross-sheet: $cross)", async ({cross, kind}) => {
  const {s, target} = await create(cross), cell = {row: 2, col: 7};
  try {
    if (kind === "conditional-format") await cf(s, cell, "=SUM(A1:B2)>0", {bgColor: "#abcdef"});
    else if (kind === "data-validation") await dv(s, cell, "=SUM(A1:B2)>0");
    else await execute(s, {kind: "dataValidation.create", sheetId: source, definition: {ranges: [range(2, 7)], condition: {kind: "list", source: {kind: "range", sheetId: source, range: range(0, 0, 1, 1)}}, allowBlank: true, invalidBehavior: "warn"}});
    cut(s, target); const before = s.snapshot(); expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    const rule = kind === "conditional-format" ? s.snapshot().workbook.sheet(source).conditionalFormats![0] : s.snapshot().workbook.sheet(source).dataValidationRules![0];
    expect(rule.ranges).toEqual([range(2, 7)]);
    expect(rule.condition).toMatchObject(kind === "list" ? {kind: "list", source: {kind: "range", sheetId: target, range: range(3, 3, 4, 4)}} : {formula: `=SUM(${cross ? "Report!" : ""}D4:E5)>0`}); await history(s, before);
  } finally {s.dispose();}
});
it.each([false, true].flatMap(cross => ["publication", "history"].map(check => ({cross, check}))))("preserves original single-revision $check contract (cross-sheet: $cross)", async ({cross}) => {
  const {s, target} = await create(cross);
  try {
    await s.clearHistory(); cut(s, target); const before = s.snapshot(); expect(before.history).toMatchObject({undoDepth: 0, redoDepth: 0});
    const publications = new Set(); const unsubscribe = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) publications.add(snapshot.workbook);});
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"}); unsubscribe(); expect(publications.size).toBe(1);
    await history(s, before); expect(s.snapshot().history).toMatchObject({undoDepth: 1, redoDepth: 0});
  } finally {s.dispose();}
});
