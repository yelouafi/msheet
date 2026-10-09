import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookToolbarFillReadModel} from "../workbook-toolbar-fill";
const id = "sheet-1";
it("exposes directional availability and dispatchable copy descriptors", async () => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  await session.pasteText("2");
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 0}}]});
  const model = getWorkbookToolbarFillReadModel(session.snapshot());
  expect(model.directions.map(({enabled}) => enabled)).toEqual([true, true, false, false]);
  expect(model.series).toMatchObject({rangeLabel: "A1:A4", defaultDirection: "down", defaultSeriesType: "number"});
  expect((await session.execute(model.directions[0].command)).status).toBe("committed");
  expect(session.snapshot().workbook.cell(id, {row: 3, col: 0})?.value).toEqual({kind: "number", value: 2});
  session.dispose();
});
it.each([
  {input: "2024-01-31", type: "date"}, {input: "Item009", type: "text-number"}, {input: "=1+1", type: "number"},
])("infers series defaults from $input and exposes horizontal directions", async ({input, type}) => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  await session.pasteText(input);
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 3}}]});
  const model = getWorkbookToolbarFillReadModel(session.snapshot());
  expect(model.directions.map(({enabled}) => enabled)).toEqual([false, false, true, true]);
  expect(model.series).toMatchObject({defaultDirection: "right", defaultSeriesType: type});
  expect((await session.execute(model.series.command)).status).toBe("committed");
  session.dispose();
});
it("disables fill for source-only, editing, fragmented and merged selections", async () => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  expect(getWorkbookToolbarFillReadModel(session.snapshot()).enabled).toBe(false);
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 0}}]});
  session.beginEdit("draft"); expect(getWorkbookToolbarFillReadModel(session.snapshot()).enabled).toBe(false); session.cancelEdit();
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [0, 2].map(col => ({start: {row: 0, col}, end: {row: 3, col}}))});
  expect(getWorkbookToolbarFillReadModel(session.snapshot()).enabled).toBe(false);
  await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, mode: "all", coveredContent: "reject"});
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 1}}]});
  expect(getWorkbookToolbarFillReadModel(session.snapshot())).toMatchObject({enabled: false, hasMerge: true});
  session.dispose();
});
it("does not let unrelated merge-planning budgets disable structurally valid fill", () => {
  const session = createWorkbookSession({rows: 10_000, cols: 13, calculationLimits: {maxMaterializedCells: 1}}, () => {});
  try {
    session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 9_988, col: 12}, end: {row: 0, col: 0}}]});
    const model = getWorkbookToolbarFillReadModel(session.snapshot());
    expect(model).toMatchObject({enabled: true, hasMerge: false, limitReached: false});
    expect(model.directions).toHaveLength(4);
    expect(model.directions.every(direction => direction.enabled)).toBe(true);
  } finally {session.dispose();}
});
it("ignores disjoint merges but disables fill for a partial merge intersection", async () => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  try {
    expect((await session.execute({kind: "cells.merge", sheetId: id,
      range: {start: {row: 3, col: 3}, end: {row: 4, col: 4}}, mode: "all", coveredContent: "reject"})).status).toBe("committed");
    session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    expect(getWorkbookToolbarFillReadModel(session.snapshot())).toMatchObject({enabled: true, hasMerge: false});
    session.select(id, {activeCell: {row: 2, col: 2}, ranges: [{start: {row: 2, col: 2}, end: {row: 3, col: 3}}]});
    expect(getWorkbookToolbarFillReadModel(session.snapshot())).toMatchObject({enabled: false, hasMerge: true});
  } finally {session.dispose();}
});
it("bounds merge metadata inspection and fails closed after the scan limit", () => {
  const session = createWorkbookSession({rows: 20_010, cols: 4}, () => {});
  try {
    session.select(id, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}]});
    const snapshot = session.snapshot(), sheet = snapshot.workbook.sheet(id);
    const merges = Object.fromEntries(Array.from({length: 10_000}, (_, index) => [String(index),
      {start: {row: index + 3, col: 1}, end: {row: index + 3, col: 2}}]));
    const read = () => getWorkbookToolbarFillReadModel({...snapshot, workbook: {...snapshot.workbook,
      sheet: () => ({...sheet, merges})}});
    expect(read()).toMatchObject({enabled: true, hasMerge: false, limitReached: false});
    merges.extra = {start: {row: 20_001, col: 1}, end: {row: 20_001, col: 2}};
    expect(read()).toMatchObject({enabled: false, limitReached: true});
    merges[0] = {start: {row: 0, col: 0}, end: {row: 1, col: 0}};
    expect(read()).toMatchObject({enabled: false, hasMerge: true, limitReached: false});
  } finally {session.dispose();}
});
