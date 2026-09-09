import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import type {WorkbookChartPresentationPatch} from "../workbook-chart-presentation";
const sheetId = "sheet-1";
async function fixture() {
  const session = createWorkbookSession({rows: 30, cols: 20}, () => {});
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 4,
    anchor: {cell: {row: 1, col: 3}, offsetX: 5, offsetY: 8, width: 500, height: 300},
    chart: {type: "line", title: "Before", source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}}},
      series: [{name: "Exact areas", valuesSource: {sheetId, areas: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}, {start: {row: 3, col: 1}, end: {row: 3, col: 1}}]}}],
      legend: {position: "bottom", overlay: false}, style: {palette: ["#abcdef"]}, axes: {primaryValue: {minimum: 0, maximum: 100, numberFormat: "0.0"}}}}});
  return session;
}
function command(session: ReturnType<typeof createWorkbookSession>, patch: WorkbookChartPresentationPatch) {
  return {kind: "session.patchChartPresentation" as const, sheetId, objectId: "object-1", expectedRevision: session.snapshot().workbook.revision, patch};
}
it("merges partial options without losing chart sources, series, axes or placement and restores exact history", async () => {
  const session = await fixture(), before = session.snapshot().workbook.document();
  const patch = {title: "After", axes: {primaryValue: {minimum: 5}}, legend: {overlay: true}, style: {palette: ["#123456"]}};
  const pending = session.execute(command(session, patch)); patch.style.palette[0] = "#999999";
  expect((await pending).status).toBe("committed");
  const after = session.snapshot().workbook.object("object-1")!;
  expect(after).toMatchObject({anchor: before.sheetObjects["object-1"].anchor, zIndex: 4,
    chart: {title: "After", legend: {position: "bottom", overlay: true}, axes: {primaryValue: {minimum: 5, maximum: 100, numberFormat: "0.0"}}, style: {palette: ["#123456"]}}});
  if (after.kind !== "chart" || before.sheetObjects["object-1"].kind !== "chart") throw new Error("Expected chart");
  expect(after.chart?.source).toEqual(before.sheetObjects["object-1"].chart?.source);
  expect(after.chart?.series).toEqual(before.sheetObjects["object-1"].chart?.series);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("resets individual options and rejects invalid or source-changing patches atomically", async () => {
  const session = await fixture();
  await session.execute(command(session, {title: null, axes: {primaryValue: null}, legend: null}));
  const object = session.snapshot().workbook.object("object-1");
  expect(object?.kind === "chart" && object.chart?.title).toBeUndefined();
  expect(object?.kind === "chart" && object.chart?.axes?.primaryValue).toBeUndefined();
  const before = session.snapshot().workbook;
  for (const patch of [{source: null}, {axes: {unknown: null}}, {title: "Must roll back", legend: {position: "invalid"}}]) {
    expect((await session.execute(command(session, patch as WorkbookChartPresentationPatch))).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(before);
  }
  const stale = command(session, {title: "Stale"});
  await session.execute(command(session, {showLegend: false}));
  expect(await session.execute(stale)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
  const protectedVersion = session.snapshot().workbook;
  expect((await session.execute(command(session, {title: "Protected"}))).status).toBe("rejected");
  expect(session.snapshot().workbook).toBe(protectedVersion); session.dispose();
});
