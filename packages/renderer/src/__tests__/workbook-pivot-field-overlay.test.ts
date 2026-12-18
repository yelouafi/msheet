import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
async function fixture() {
  const session = createWorkbookSession({rows: 100, cols: 30}, error => {throw error;});
  await session.pasteText("Region\tCity\tSales\nEast\tBoston\t20\nWest\tMiami\t30");
  await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "city", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region", "city"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  return session;
}
const viewport = {width: 1000, height: 400, scrollLeft: 0, scrollTop: 0};
it("places retained field controls in their cells and exposes compact field choices", async () => {
  const session = await fixture(), before = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(before.pivotFields.map(model => model.readModel.label)).toEqual(["Region", "City"]);
  for (const model of before.pivotFields) {
    expect(model.buttonRect.width).toBe(24);
    expect(model.buttonRect.left + model.buttonRect.width).toBeLessThanOrEqual(model.paneRect.width);
    expect(model.buttonRect.top + model.buttonRect.height).toBeLessThanOrEqual(model.paneRect.height);
  }
  const definition = session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition;
  await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition, reportLayout: "compact"}}]});
  const compact = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(compact.pivotFields).toHaveLength(1); expect(compact.pivotFields[0].readModel.fields.map(field => field.id)).toEqual(["region", "city"]);
  expect(before.pivotFields).toHaveLength(2); session.dispose();
});
it("keeps the frame available when optional header discovery fails", async () => {
  const session = await fixture(), snapshot = session.snapshot();
  for (const method of ["pivotFieldHeaders", "pivotEditor"] as const) {
    const failed = {...snapshot, workbook: {...snapshot.workbook, [method]: () => {throw new Error("Header read unavailable");}}};
    expect(createWorkbookGridFrame(failed, viewport).pivotFields).toEqual([]);
  }
  expect(createWorkbookGridFrame(snapshot, viewport).pivotFields).toHaveLength(2);
  session.dispose();
});
it("keeps frozen headers pinned and removes hidden or clipped controls", async () => {
  const session = await fixture();
  await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 5});
  await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 150});
  const snapshot = session.snapshot(), initial = createWorkbookGridFrame(snapshot, viewport);
  const scrolled = createWorkbookGridFrame(snapshot, {...viewport, scrollLeft: 65, scrollTop: 120});
  const region = (frame: typeof initial) => frame.pivotFields.find(model => model.readModel.fieldId === "region")!;
  expect(region(initial)).toBeDefined(); expect(region(scrolled).buttonRect).toEqual(region(initial).buttonRect);
  expect(region(scrolled).paneRect).toEqual(region(initial).paneRect);
  expect(new Set(scrolled.pivotFields.map(model => model.id)).size).toBe(scrolled.pivotFields.length);
  await session.execute({kind: "sheet.setAxisVisibility", sheetId: "sheet-1", axis: "row", writes: [{index: 0, hidden: true}]});
  expect(createWorkbookGridFrame(session.snapshot(), viewport).pivotFields).toEqual([]);
  session.dispose();
});

it("places report filters at the retained top-right corner across frozen panes", async () => {
  const session = await fixture();
  const definition = session.snapshot().workbook.pivotEditor("pivot-1")!.report.definition;
  await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition, filters: [
    {kind: "items", id: "region-filter", fieldId: "region", mode: "exclude", items: []},
    {kind: "items", id: "city-filter", fieldId: "city", mode: "exclude", items: []},
  ]}}]});
  await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 8});
  await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 150});
  const snapshot = session.snapshot(), wide = {...viewport, width: 1500};
  expect(createWorkbookGridFrame(snapshot, viewport).pivotReportFilters).toEqual([]);
  const initial = createWorkbookGridFrame(snapshot, wide);
  expect(initial.pivotReportFilters.map(model => model.readModel.filterId)).toEqual(["region-filter", "city-filter"]);
  expect(initial.pivotReportFilters[0].buttonRect.left - initial.pivotReportFilters[1].buttonRect.left).toBe(26);
  const scrolled = createWorkbookGridFrame(snapshot, {...wide, scrollLeft: 150, scrollTop: 100});
  expect(scrolled.pivotReportFilters).toEqual(initial.pivotReportFilters);
  for (const model of scrolled.pivotReportFilters) {
    expect(model.buttonRect.left).toBeGreaterThanOrEqual(0);
    expect(model.buttonRect.left + model.buttonRect.width).toBeLessThanOrEqual(model.paneRect.width);
    expect(model.buttonRect.top + model.buttonRect.height).toBeLessThanOrEqual(model.paneRect.height);
  }
  expect(createWorkbookGridFrame({...snapshot, workbook: {...snapshot.workbook, pivotEditor: () => {throw Error("unavailable");}}}, viewport).pivotReportFilters).toEqual([]);
  await session.execute({kind: "sheet.setAxisVisibility", sheetId: "sheet-1", axis: "row", writes: [{index: 0, hidden: true}]});
  expect(createWorkbookGridFrame(session.snapshot(), viewport).pivotReportFilters).toEqual([]);
  session.dispose();
});

it("outlines only the active report and clips its true edges across panes", async () => {
  const session = await fixture();
  expect(createWorkbookGridFrame(session.snapshot(), viewport).pivotOutline).toEqual([]);
  session.goTo("E1");
  const initial = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(initial.pivotOutline).toHaveLength(1);
  expect(initial.pivotOutline[0].rect).toMatchObject({left: 400, top: 0, width: 300});
  await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 5});
  const split = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(split.pivotOutline).toHaveLength(4);
  // All pieces describe the same complete report; pane clipping removes the
  // internal borders that drawing a border on the visible fragment would add.
  expect(split.pivotOutline.every(piece => piece.rect.width === 300 && piece.rect.height === initial.pivotOutline[0].rect.height)).toBe(true);
  expect(split.pivotOutline.some(piece => piece.rect.left < 0)).toBe(true);
  const scrolled = createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 150, scrollTop: 30});
  expect(scrolled.pivotOutline.some(piece => piece.rect.top < 0)).toBe(true);
  session.goTo("J20"); expect(createWorkbookGridFrame(session.snapshot(), viewport).pivotOutline).toEqual([]);
  session.dispose();
});
