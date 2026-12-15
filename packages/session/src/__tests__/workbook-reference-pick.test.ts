import {afterEach, expect, it} from "vitest";
import {createWorkbookSession, type WorkbookSession} from "../workbook-session";
import {getWorkbookReferencePickReadModel, type WorkbookReferencePickRequest} from "../workbook-reference-pick";

const sessions: WorkbookSession[] = [];
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
async function fixture(locale?: "fr-FR") {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  sessions.push(session);
  if (locale) await session.execute({kind: "workbook.setSettings", settings: {locale, functionLanguage: "fr"}});
  await session.createSheet("Other Sheet");
  await session.createSheet("Third");
  session.select("sheet-1", {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 2}}]});
  return session;
}
const range = (top: number, left: number, bottom: number, right: number) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});
const pick = (overrides: Partial<WorkbookReferencePickRequest> = {}): WorkbookReferencePickRequest =>
  ({targetId: "field", mode: "range", allowMultiple: false, sheetPolicy: "any", ownerSheetId: "sheet-1", ...overrides});
const projection = (session: WorkbookSession) => getWorkbookReferencePickReadModel(session.snapshot())?.projection ?? null;
const priorSelection = {activeSheetId: "sheet-1", selection: {activeCell: {row: 1, col: 1}, ranges: [range(1, 1, 2, 2)]}};

it("projects the live selection, commits the reference and restores the captured selection", async () => {
  const session = await fixture();
  expect(session.beginReferencePick(pick())).toBe(true);
  expect(session.snapshot().referencePick).toMatchObject({targetId: "field", prior: priorSelection});
  expect(getWorkbookReferencePickReadModel(session.snapshot())).toEqual({targetId: "field", mode: "range", sheetPolicy: "any",
    ownerSheetId: "sheet-1", projection: null, error: null});
  session.select("sheet-1", {activeCell: {row: 4, col: 3}, ranges: [range(4, 3, 1, 0)]});
  expect(projection(session)).toEqual({sheetId: "sheet-1", ranges: [range(1, 0, 4, 3)], reference: "A2:D5", value: "A2:D5", cursor: 5});
  session.select("sheet-2", {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 1, 1)]});
  expect(projection(session)?.reference).toBe("'Other Sheet'!A1:B2");
  expect(session.commitReferencePick()).toEqual({status: "committed", targetId: "field", sheetId: "sheet-2", ranges: [range(0, 0, 1, 1)],
    reference: "'Other Sheet'!A1:B2", value: "'Other Sheet'!A1:B2", cursor: 19});
  expect(session.snapshot()).toMatchObject({...priorSelection, referencePick: null});
  expect(session.commitReferencePick()).toEqual({status: "rejected", code: "notPicking"});
  expect(session.cancelReferencePick()).toBe(false);
});

it("commits nothing when the selection never moved, and cancel restores the selection and selected object", async () => {
  const session = await fixture();
  expect((await session.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {source: {kind: "range", sheetId: "sheet-1", orientation: "columns", range: range(0, 0, 2, 1)}}}})).status).toBe("committed");
  session.select("sheet-1", priorSelection.selection);
  expect(session.selectSheetObject("object-1")).toBe(true);
  session.beginReferencePick(pick());
  expect(session.commitReferencePick()).toEqual({status: "unchanged", targetId: "field"});
  expect(session.snapshot()).toMatchObject({...priorSelection, selectedSheetObjectId: "object-1"});
  session.beginReferencePick(pick());
  session.select("sheet-3", {activeCell: {row: 5, col: 5}, ranges: [range(5, 5, 5, 5)]});
  // A second field starting while the first is picking keeps the selection captured before any pick.
  session.beginReferencePick(pick({targetId: "other-field", mode: "formula"}));
  expect(session.snapshot().referencePick).toMatchObject({targetId: "other-field", prior: priorSelection});
  expect(session.cancelReferencePick()).toBe(true);
  expect(session.snapshot()).toMatchObject({...priorSelection, selectedSheetObjectId: "object-1", referencePick: null});
  // A field abandoned because its surface closed restores the cells but leaves the object (and its panel) unselected.
  session.beginReferencePick(pick());
  session.select("sheet-2", {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 0)]});
  expect(session.cancelReferencePick({reselectObject: false})).toBe(true);
  expect(session.snapshot()).toMatchObject({...priorSelection, selectedSheetObjectId: null, referencePick: null});
});

it("joins multiple ranges with the locale's list separator and keeps only the last range for a single-range field", async () => {
  const multiple = {activeCell: {row: 0, col: 2}, ranges: [range(0, 0, 1, 0), range(0, 2, 1, 2)]};
  const en = await fixture();
  en.beginReferencePick(pick({allowMultiple: true}));
  en.select("sheet-1", multiple);
  expect(projection(en)?.reference).toBe("A1:A2, C1:C2");
  en.beginReferencePick(pick({allowMultiple: false}));
  expect(projection(en)).toMatchObject({reference: "C1:C2", ranges: [range(0, 2, 1, 2)]});
  const fr = await fixture("fr-FR");
  fr.beginReferencePick(pick({allowMultiple: true}));
  fr.select("sheet-2", multiple);
  expect(projection(fr)?.reference).toBe("'Other Sheet'!A1:A2; 'Other Sheet'!C1:C2");
  fr.beginReferencePick(pick({mode: "formula", allowMultiple: true, input: {value: "=SOMME(", selectionStart: 7, selectionEnd: 7}}));
  expect(projection(fr)).toMatchObject({value: "=SOMME('Other Sheet'!A1:A2; 'Other Sheet'!C1:C2", cursor: 47});
});

it("inserts a formula-mode reference at the captured caret and turns a constant into a formula", async () => {
  const session = await fixture();
  session.beginReferencePick(pick({mode: "formula", input: {value: "=A1+*2", selectionStart: 4, selectionEnd: 4}}));
  session.select("sheet-1", {activeCell: {row: 3, col: 1}, ranges: [range(3, 1, 3, 1)]});
  expect(projection(session)).toMatchObject({reference: "B4", value: "=A1+B4*2", cursor: 6});
  // Moving the selection again replaces the reference instead of appending another one.
  session.select("sheet-1", {activeCell: {row: 4, col: 2}, ranges: [range(4, 2, 5, 2)]});
  expect(projection(session)).toMatchObject({value: "=A1+C5:C6*2", cursor: 9});
  session.beginReferencePick(pick({mode: "formula", input: {value: "10", selectionStart: 2, selectionEnd: 2}}));
  expect(projection(session)).toMatchObject({value: "=C5:C6"});
});

it("restores to the nearest visible sheet when the captured sheet is hidden or deleted mid-pick", async () => {
  const hidden = await fixture();
  hidden.select("sheet-2", {activeCell: {row: 3, col: 3}, ranges: [range(3, 3, 4, 4)]});
  hidden.beginReferencePick(pick({ownerSheetId: "sheet-2"}));
  hidden.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 0)]});
  expect((await hidden.execute({kind: "sheet.setVisibility", sheetId: "sheet-2", visibility: "hidden"})).status).toBe("committed");
  expect(hidden.cancelReferencePick()).toBe(true);
  // A hidden tab keeps its position: its next visible neighbor wins.
  expect(hidden.snapshot()).toMatchObject({activeSheetId: "sheet-3", selection: {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 0)]},
    referencePick: null});

  const deleted = await fixture();
  deleted.select("sheet-2", {activeCell: {row: 3, col: 3}, ranges: [range(3, 3, 4, 4)]});
  deleted.beginReferencePick(pick({ownerSheetId: "sheet-2"}));
  deleted.select("sheet-3", {activeCell: {row: 1, col: 1}, ranges: [range(1, 1, 1, 1)]});
  expect((await deleted.execute({kind: "sheet.delete", sheetId: "sheet-2"})).status).toBe("committed");
  expect(deleted.commitReferencePick()).toMatchObject({status: "committed", reference: "Third!B2"});
  // A deleted tab has no position: the first visible sheet wins.
  expect(deleted.snapshot()).toMatchObject({activeSheetId: "sheet-1", selection: {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 0)]}});

});

it("rejects a cross-sheet pick into an owner-only field inline and keeps picking", async () => {
  const session = await fixture();
  session.beginReferencePick(pick({sheetPolicy: "owner"}));
  session.select("sheet-2", {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 2, 0)]});
  expect(getWorkbookReferencePickReadModel(session.snapshot())).toMatchObject({error: "crossSheet", projection: {reference: "'Other Sheet'!A1:A3"}});
  expect(session.commitReferencePick()).toEqual({status: "rejected", code: "crossSheet"});
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-2", referencePick: {targetId: "field"}});
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 2, 0)]});
  expect(getWorkbookReferencePickReadModel(session.snapshot())?.error).toBeNull();
  expect(session.commitReferencePick()).toMatchObject({status: "committed", reference: "A1:A3"});
  expect(session.snapshot()).toMatchObject(priorSelection);
});

it("refuses to begin while a cell edit is open and validates the request", async () => {
  const session = await fixture();
  expect(() => session.beginReferencePick(pick({ownerSheetId: "missing"}))).toThrow(TypeError);
  expect(() => session.beginReferencePick(pick({mode: "range", input: {value: "", selectionStart: 0, selectionEnd: 0}}))).toThrow(TypeError);
  expect(() => session.beginReferencePick(pick({mode: "formula", input: {value: "=", selectionStart: 2, selectionEnd: 2}}))).toThrow(TypeError);
  session.beginEdit("=");
  expect(session.beginReferencePick(pick())).toBe(false);
  expect(session.snapshot().referencePick).toBeNull();
});

it("keeps projecting once the selection has moved, including back to the captured selection", async () => {
  const session = await fixture();
  session.beginReferencePick(pick());
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 0)]});
  session.select("sheet-1", priorSelection.selection);
  expect(projection(session)).toMatchObject({reference: "B2:C3"});
  expect(session.commitReferencePick()).toMatchObject({status: "committed", value: "B2:C3"});
  // A field that starts while the selection is already elsewhere projects it at once.
  session.beginReferencePick(pick());
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 0)]});
  session.beginReferencePick(pick({targetId: "second"}));
  expect(projection(session)).toMatchObject({reference: "A1"});
  session.cancelReferencePick();
  session.beginReferencePick(pick({targetId: "third"}));
  expect(projection(session)).toBeNull();
  // A grid gesture on the selected cells picks them although the selection never moved.
  expect(session.markReferencePickGesture()).toBe(true);
  expect(projection(session)).toMatchObject({reference: "B2:C3"});
  expect(session.commitReferencePick()).toMatchObject({status: "committed", value: "B2:C3"});
  expect(session.markReferencePickGesture()).toBe(false);
});

it("projects the defined-name form for an absolute range field, always sheet-qualified", async () => {
  const session = await fixture();
  expect(() => session.beginReferencePick(pick({mode: "formula", style: "absolute"}))).toThrow(TypeError);
  session.beginReferencePick(pick({style: "absolute"}));
  session.select("sheet-1", {activeCell: {row: 2, col: 3}, ranges: [range(2, 3, 4, 4)]});
  expect(projection(session)).toMatchObject({reference: "='Sheet1'!$D$3:$E$5", value: "='Sheet1'!$D$3:$E$5"});
  session.select("sheet-2", {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 0)]});
  expect(session.commitReferencePick()).toMatchObject({status: "committed", sheetId: "sheet-2", value: "='Other Sheet'!$A$1"});
  expect(session.snapshot()).toMatchObject(priorSelection);
});

it("projects the fixed form for a dialog range field: absolute, qualified only off the owner sheet", async () => {
  const session = await fixture();
  expect(() => session.beginReferencePick(pick({mode: "formula", style: "fixed"}))).toThrow(TypeError);
  session.beginReferencePick(pick({style: "fixed", allowMultiple: true}));
  session.select("sheet-1", {activeCell: {row: 2, col: 3}, ranges: [range(2, 3, 4, 4), range(6, 0, 6, 0)]});
  expect(projection(session)).toMatchObject({reference: "$D$3:$E$5, $A$7", value: "=$D$3:$E$5, $A$7", cursor: 16});
  session.select("sheet-2", {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 1, 1)]});
  expect(session.commitReferencePick()).toMatchObject({status: "committed", sheetId: "sheet-2", value: "='Other Sheet'!$A$1:$B$2"});
  expect(session.snapshot()).toMatchObject(priorSelection);
});

it("names a picked range by its defined name in formula mode", async () => {
  const session = await fixture();
  expect((await session.execute({kind: "name.setRange", name: "Sales", sheetId: "sheet-1", ...range(0, 0, 1, 1)})).status).toBe("committed");
  session.beginReferencePick(pick({mode: "formula", input: {value: "=", selectionStart: 1, selectionEnd: 1}}));
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 1, 1)]});
  expect(projection(session)).toMatchObject({reference: "Sales", value: "=Sales"});
});
