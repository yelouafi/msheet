import { expect, it } from "vitest";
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

it("matches legacy preset edge ownership around a merged cell inside a larger selection", async () => {
  const {SpreadsheetEngine} = await import("@msheet/workbook");
  const {SpreadsheetSession} = await import("../SpreadsheetSession");
  const presets = ["all", "outer", "inner", "horizontal", "vertical", "top", "right", "bottom", "left", "none"] as const;
  for (const preset of presets) {
    const engine = new SpreadsheetEngine({persistence: null, rows: 10, cols: 10});
    const legacy = new SpreadsheetSession(engine), sheetId = legacy.getState().activeSheetId;
    legacy.selection.setRange({row: 0, col: 0}, {row: 1, col: 1});
    legacy.toolbar.mergeSelection("all");
    legacy.selection.setRange({row: 0, col: 0}, {row: 2, col: 2});
    legacy.toolbar.applyBorderPreset(preset);
    const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
    await session.execute({kind: "cells.merge", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"});
    session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    await session.applyBorderPreset(preset);
    const styles = (edges: NonNullable<ReturnType<typeof engine.getSheet>>["borderEdges"]) => Object.fromEntries(Object.entries(edges ?? {}).map(([key, edge]) => [key, {
      start: edge.start?.style, end: edge.end?.style,
    }]));
    expect(styles(session.snapshot().workbook.sheet("sheet-1").borderEdges), preset).toEqual(styles(engine.getSheet(sheetId)!.borderEdges));
    session.dispose();
  }
});
it("derives the active stroke from both width and line style", () => {
  const session = createWorkbookSession({}, () => {});
  let model = getWorkbookToolbarBordersReadModel(session.snapshot());
  expect(model.strokes.filter(stroke => stroke.active).map(stroke => stroke.id)).toEqual(["thin"]);
  session.setBorderStyle(model.strokes.find(stroke => stroke.id === "double")!.style);
  model = getWorkbookToolbarBordersReadModel(session.snapshot());
  expect(model.strokes.filter(stroke => stroke.active).map(stroke => stroke.id)).toEqual(["double"]);
  session.setBorderStyle({width: 2, lineStyle: "dashed"});
  expect(getWorkbookToolbarBordersReadModel(session.snapshot()).strokes.some(stroke => stroke.active)).toBe(false);
  session.dispose();
});
