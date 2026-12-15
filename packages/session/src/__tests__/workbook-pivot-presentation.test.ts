import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../workbook-pivot-editor";
import type {WorkbookPivotPresentationPatch} from "../workbook-pivot-presentation";
async function fixture() {
  const session = createWorkbookSession({rows: 40, cols: 20}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Region\tMonth\tSales\nEast\tJan\t10\nEast\tFeb\t20\nWest\tJan\t30");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 8, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["region", "month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region", "month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const read = () => getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
  const patch = (patch: WorkbookPivotPresentationPatch) => {const model = read(); return session.execute({kind: "session.patchPivotPresentation",
    pivotId: model.pivotId, sheetId: model.sheetId, expectedRevision: model.expectedRevision, patch});};
  return {session, read, patch};
}
it("changes report layout and grand totals through descriptors and restores the exact report", async () => {
  const {session, read} = await fixture(), initial = read(), before = session.snapshot().workbook.document();
  expect(initial.presentation.itemLabels.isEffective).toBe(true);
  const compact = initial.presentation.reportLayout.options.find(option => option.layout === "compact")!.command!;
  expect((await session.execute(compact)).status).toBe("committed");
  expect(read().presentation.itemLabels.isEffective).toBe(false);
  expect(read().retained!.range!.end.col - read().retained!.range!.start.col).toBeLessThan(initial.retained!.range!.end.col - initial.retained!.range!.start.col);
  const compactBefore = read();
  expect((await session.execute(compactBefore.presentation.grandTotals.options.find(option => option.mode === "off")!.command!)).status).toBe("committed");
  expect(read().retained!.range!.end.row).toBeLessThan(compactBefore.retained!.range!.end.row);
  expect(await session.execute(compact)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.undo(); await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  expect(initial.report.definition.reportLayout).toBe("tabular"); session.dispose();
});
it("merges and resets styles without changing field placement or unrelated options", async () => {
  const {session, read, patch} = await fixture(), initial = read();
  expect((await patch({style: {styleId: "mediumGreen", bandedRows: true}, repeatItemLabels: false})).status).toBe("committed");
  expect((await patch({style: {showColumnHeaders: false, bandedRows: undefined}})).status).toBe("committed");
  expect(read().report.definition).toMatchObject({rowFieldIds: initial.report.definition.rowFieldIds, measures: initial.report.definition.measures,
    repeatItemLabels: false, style: {styleId: "mediumGreen", bandedRows: true, showColumnHeaders: false}});
  const styles = session.snapshot().workbook.pivotCellStyles("sheet-1", read().retained!.range!);
  expect(styles.length).toBeGreaterThan(0);
  expect((await session.execute(read().presentation.style.resetCommand!)).status).toBe("committed");
  expect(read().report.definition.style).toMatchObject({styleId: "none", bandedRows: false, showColumnHeaders: true});
  expect(read().report.definition.repeatItemLabels).toBe(false);
  session.dispose();
});
it("rejects unsupported settings and edits under protection without publication", async () => {
  const {session, read, patch} = await fixture(), before = session.snapshot().workbook;
  for (const input of [{reportLayout: "unknown"}, {grandTotalMode: "unknown"}, {repeatItemLabels: 1}, {style: {bandedRows: "yes"}},
    {style: {styleId: "unknown"}}, {measures: []}, {style: {extra: true}}]) {
    expect((await patch(input as WorkbookPivotPresentationPatch)).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(before);
  }
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
  expect(read().presentation.style.presets).toHaveLength(3);
  expect(read().presentation.style.presets.every(preset => preset.command === null)).toBe(true);
  expect((await patch({reportLayout: "compact"})).status).toBe("rejected");
  session.dispose();
});

it("disables ineffective style controls without discarding their retained settings", async () => {
  const {session, read, patch} = await fixture();
  await patch({style: {styleId: "mediumGreen", bandedColumns: true}});
  const before = session.snapshot().workbook.document();
  expect(read().presentation.style.isEffective).toBe(true);
  await patch({style: {styleId: "none"}});
  expect(read().presentation.style.isEffective).toBe(false);
  expect(read().presentation.style.options.find(option => option.id === "bandedColumns")!.checked).toBe(true);
  await session.undo();
  expect(read().presentation.style.isEffective).toBe(true);
  expect(session.snapshot().workbook.document()).toEqual(before);
  session.dispose();
});
