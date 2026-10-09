import { expect, it, vi } from "vitest";
vi.mock("../SpreadsheetSession",()=>{throw Error("Use current session");});
import mergedBorderFixtures from "./fixtures/merged-border-presets-legacy.json";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookToolbarBordersReadModel } from "../workbook-toolbar-borders";
import { createSelection } from "@msheet/core/selection";

it("keeps border preferences outside workbook history and owns submitted style and selection", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const initial = session.snapshot();
  const input = {color: "#f00", width: 2, lineStyle: "dashed" as const};
  session.setBorderStyle(input); input.color = "#0f0";
  expect(session.snapshot().workbook).toBe(initial.workbook);
  expect(session.snapshot().history).toBe(initial.history);
  expect(session.snapshot().borderStyle).toEqual({color: "#ff0000", width: 2, lineStyle: "dashed"});
  const model = getWorkbookToolbarBordersReadModel(session.snapshot());
  expect(model.hasSelectionBorders).toBe(false);
  const pending = session.execute(model.presets.find(option => option.preset === "outer")!.command);
  session.setBorderStyle({color: "#00f"});
  session.select("sheet-1", createSelection({row: 5, col: 5}));
  expect((await pending).status).toBe("committed");
  const edges = session.snapshot().workbook.sheet("sheet-1").borderEdges;
  expect(Object.keys(edges)).toHaveLength(4);
  expect(edges["h:0:0"]).toMatchObject({end: {style: {color: "#ff0000", width: 2, lineStyle: "dashed"}}});
  expect(model.style.color).toBe("#ff0000");
  await session.undo();
  expect(session.snapshot().workbook.sheet("sheet-1").borderEdges).toEqual({});
  expect(session.snapshot().borderStyle.color).toBe("#0000ff");
  await session.redo();
  session.select("sheet-1", createSelection({row: 0, col: 0}));
  expect(getWorkbookToolbarBordersReadModel(session.snapshot()).hasSelectionBorders).toBe(true);
  expect((await session.applyBorderPreset("none")).status).toBe("committed");
  expect(session.snapshot().workbook.sheet("sheet-1").borderEdges).toEqual({});
  const beforeInvalid = session.snapshot();
  expect(() => session.setBorderStyle({color: "invalid-color"})).toThrow("Invalid border style");
  expect(session.snapshot()).toBe(beforeInvalid);
  session.dispose();
});

it.each(["all", "outer", "inner", "horizontal", "vertical", "top", "right", "bottom", "left", "none"] as const)("preserves captured merged-cell border ownership for %s", async preset => {
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  try {
    await session.execute({kind: "cells.merge", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"});
    session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    const before = session.snapshot();
    const outcome = await session.applyBorderPreset(preset);
    const after = session.snapshot();
    const edges = after.workbook.sheet("sheet-1").borderEdges;
    const styles = Object.fromEntries(Object.entries(edges).map(([key, edge]) => [key, {
      ...(edge.start ? {start: edge.start.style} : {}), ...(edge.end ? {end: edge.end.style} : {}),
    }]));
    expect(styles).toEqual(mergedBorderFixtures[preset]);
    if (preset === "none") {
      expect(outcome.status).toBe("unchanged");expect(after.history).toEqual(before.history);
    } else {
      expect(outcome.status).toBe("committed");expect(after.history.undoDepth).toBe(before.history.undoDepth+1);
      await session.undo();expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      await session.redo();expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    }
  } finally {session.dispose();}
});
it("derives the active stroke from both width and line style", () => {
  const session = createWorkbookSession({}, () => {});
  let model = getWorkbookToolbarBordersReadModel(session.snapshot());
  expect(model.strokes.filter(stroke => stroke.active).map(stroke => stroke.id)).toEqual(["thin"]);
  session.setBorderStyle(model.strokes.find(stroke => stroke.id === "double")!.style);
  model = getWorkbookToolbarBordersReadModel(session.snapshot());
  expect(model.strokes.filter(stroke => stroke.active).map(stroke => stroke.id)).toEqual(["double"]);
  session.setBorderStyle({width: 2, lineStyle: "dashed"});
  expect(getWorkbookToolbarBordersReadModel(session.snapshot()).strokes).toHaveLength(6);
  expect(getWorkbookToolbarBordersReadModel(session.snapshot()).strokes.some(stroke => stroke.active)).toBe(false);
  session.dispose();
});
