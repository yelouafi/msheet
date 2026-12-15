import {expect, it} from "vitest";
import {createWorkbookSession, type WorkbookSession} from "../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../workbook-pivot-editor";
import {getWorkbookSlicerEditorReadModel} from "../workbook-slicer-editor";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";

// Live pivot and slicer panel fields commit whenever their text differs (docs/ui-shell.md, "Apply semantics"); the
// session decides that an unchanged value is a no-op. Every wrapper those fields commit through must add no history
// entry and change nothing when it repeats the current value.
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 12}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  expect((await session.execute({kind: "slicer.create", definition: {sheetId, name: "Months", zIndex: 0,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "month", pivotTableIds: ["pivot-1"]}}})).status).toBe("committed");
  return session;
}
const pivot = (session: WorkbookSession) => getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
const measureTarget = (session: WorkbookSession) => pivot(session).measures.find(measure => measure.id === "sales")!.target!;
const slicerTarget = (session: WorkbookSession) => getWorkbookSlicerEditorReadModel(session.snapshot(), "object-1")!.target!;

type Run = (session: WorkbookSession) => ReturnType<WorkbookSession["execute"]>;
const slicerName = (session: WorkbookSession) => session.snapshot().workbook.object("object-1")?.name;
const measure = (session: WorkbookSession) => pivot(session).report.definition.measures.find(item => item.id === "sales");
// Each value differs from the fixture: the first call commits it (checked by `read`), the repeat changes nothing.
const cases: readonly [name: string, run: Run, read: (session: WorkbookSession) => unknown, expected: unknown][] = [
  ["slicer rename", session => session.execute({...slicerTarget(session), edit: {kind: "rename", name: "Regions"}}), slicerName, "Regions"],
  ["slicer rename with surrounding spaces", session => session.execute({...slicerTarget(session), edit: {kind: "rename", name: "  Regions "}}), slicerName, "Regions"],
  ["pivot rename", session => {const model = pivot(session); return session.execute({kind: "session.renamePivot", pivotId: "pivot-1",
    sheetId: model.sheetId, expectedRevision: model.expectedRevision, name: "Revenue"});}, session => pivot(session).report.name, "Revenue"],
  ["measure caption", session => session.execute({...measureTarget(session), patch: {caption: "Total sales"}}), session => measure(session)?.caption, "Total sales"],
  ["measure custom number format", session => session.execute({...measureTarget(session), patch: {displayFormat: "0.0 \"units\""}}),
    session => measure(session)?.displayFormat, "0.0 \"units\""],
  ["measure preset number format", session => session.execute({...measureTarget(session), patch: {displayFormat: "0.00%"}}), session => measure(session)?.displayFormat, "0.00%"],
];

// The same, from the state the objects were created in (no earlier edit normalized their stored definitions).
const unchangedCases: readonly [name: string, run: (session: WorkbookSession) => ReturnType<WorkbookSession["execute"]>][] = [
  ["slicer rename", session => session.execute({...slicerTarget(session), edit: {kind: "rename", name: "Months"}})],
  ["slicer rename with surrounding spaces", session => session.execute({...slicerTarget(session), edit: {kind: "rename", name: " Months "}})],
  ["pivot rename", session => {const model = pivot(session); return session.execute({kind: "session.renamePivot", pivotId: "pivot-1",
    sheetId: model.sheetId, expectedRevision: model.expectedRevision, name: "Report"});}],
  ["measure caption", session => session.execute({...measureTarget(session), patch: {caption: "Sales"}})],
  ["measure automatic number format", session => session.execute({...measureTarget(session), patch: {displayFormat: null}})],
];

it.each(unchangedCases)("%s with the created value adds no history entry", async (_name, run) => {
  const session = await fixture(), before = session.snapshot();
  const outcome = await run(session);
  const after = session.snapshot();
  expect(outcome.status).toBe("unchanged");
  expect(after.history.undoDepth).toBe(before.history.undoDepth);
  expect(after.workbook.document()).toEqual(before.workbook.document());
  session.dispose();
});

it("a real rename of a slicer without a stored presentation commits one entry and undo restores the exact object", async () => {
  const session = await fixture(), before = session.snapshot(), prior = before.workbook.object("object-1");
  expect(prior?.kind === "slicer" ? prior.slicer.presentation : "not a slicer").toBeUndefined();
  const outcome = await session.execute({...slicerTarget(session), edit: {kind: "rename", name: " Regions "}});
  expect(outcome.status).toBe("committed");
  const renamed = session.snapshot().workbook.object("object-1");
  expect(renamed?.name).toBe("Regions");
  expect(renamed?.kind === "slicer" ? renamed.slicer.presentation ?? "list" : "not a slicer").toBe("list");
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  await session.undo();
  expect(session.snapshot().workbook.object("object-1")).toEqual(prior);
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  session.dispose();
});

it("a same-name slicer rename leaves the presentation absent through a native save and reload", async () => {
  const session = await fixture();
  expect((await session.execute({...slicerTarget(session), edit: {kind: "rename", name: "Months"}})).status).toBe("unchanged");
  const adapter = new RuntimeMsheetFormatAdapter({});
  const reloaded = await adapter.import((await adapter.export(session.snapshot().workbook.document())).bytes);
  const slicer = reloaded.document.sheetObjects["object-1"];
  expect(slicer?.name).toBe("Months");
  expect(slicer?.kind === "slicer" ? Object.hasOwn(slicer.slicer, "presentation") : "not a slicer").toBe(false);
  session.dispose();
});

it.each(cases)("%s repeated with the current value adds no history entry", async (_name, run, read, expected) => {
  const session = await fixture(), initial = session.snapshot().history.undoDepth;
  expect(read(session)).not.toEqual(expected);
  const first = await run(session);
  expect(first.status).toBe("committed");
  expect(read(session)).toEqual(expected);
  expect(session.snapshot().history.undoDepth).toBe(initial + 1);
  const before = session.snapshot();
  const repeated = await run(session);
  const after = session.snapshot();
  expect(repeated.status).toBe("unchanged");
  expect(after.history.undoDepth).toBe(before.history.undoDepth);
  expect(after.workbook.revision).toBe(before.workbook.revision);
  expect(after.workbook.document()).toEqual(before.workbook.document());
  session.dispose();
});
