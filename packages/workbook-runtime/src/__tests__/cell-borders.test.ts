import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { WorkbookCommand } from "../commands";

it("stores both owners of a shared edge with restorable precedence and exact history", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  const first = {kind: "cells.borders" as const, sheetId: "sheet-1", writes: [{row: 0, col: 0, side: "bottom" as const, style: {color: "#f00"}}]};
  await runtime.execute(first);
  expect(await runtime.execute(first)).toMatchObject({status: "unchanged"});
  await runtime.execute({kind: "cells.borders", sheetId: "sheet-1", writes: [{row: 1, col: 0, side: "top", style: {color: "#00f", width: 2}}]});
  const before = runtime.read().state;
  expect(before.document.sheets["sheet-1"].borderEdges["h:1:0"]).toMatchObject({start: {order: 1, style: {color: "#ff0000"}}, end: {order: 2, style: {color: "#0000ff"}}});
  const promoted = await runtime.execute(first);
  expect(promoted.status).toBe("committed");
  if (promoted.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.document.sheets["sheet-1"].borderEdges["h:1:0"].start?.order).toBe(3);
  expect(after.calculation).toBe(before.calculation);
  await runtime.restore(promoted.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(promoted.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  await runtime.execute({kind: "cells.borders", sheetId: "sheet-1", writes: [{row: 0, col: 0, side: "bottom", style: null}]});
  expect(runtime.read().state.document.sheets["sheet-1"].borderEdges["h:1:0"]).toEqual({end: before.document.sheets["sheet-1"].borderEdges["h:1:0"].end});
  expect(runtime.read().state.identities.nextBorderOrder).toBe(after.identities.nextBorderOrder);
});

it("owns caller styles and deduplicates net-zero writes before allocating precedence or growing the grid", async () => {
  const runtime = new WorkbookRuntime({rows: 5, cols: 5}, () => {});
  const before = runtime.read().state;
  expect(await runtime.execute({kind: "cells.borders", sheetId: "sheet-1", writes: [
    {row: 100, col: 100, side: "right", style: {}}, {row: 100, col: 100, side: "right", style: null},
  ]})).toMatchObject({status: "unchanged"});
  expect(runtime.read().state).toBe(before);
  const style = {color: "#f00"};
  const pending = runtime.execute({kind: "cells.borders", sheetId: "sheet-1", writes: [{row: 6, col: 7, side: "right", style}]});
  style.color = "#00f";
  expect(await pending).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.sheets["sheet-1"]).toMatchObject({gridRows: 7, gridCols: 8,
    borderEdges: {"v:8:6": {start: {style: {color: "#ff0000"}}}}});
});

it("discards prior border writes on invalid style, exhausted budget or later batch rejection", async () => {
  const runtime = new WorkbookRuntime({calculationLimits: {maxMaterializedCells: 2}}, () => {});
  const before = runtime.read().state;
  let notifications = 0; runtime.subscribe(() => notifications++);
  for (const style of [{color: "wrong"}, {lineStyle: "wave"}, {width: Infinity}, {unknown: true}]) {
    expect(await runtime.execute({kind: "cells.borders", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, side: "bottom", style: {}}, {row: 1, col: 0, side: "bottom", style},
    ]} as unknown as WorkbookCommand)).toMatchObject({status: "rejected", code: "invalidCellBorder"});
    expect(runtime.read().state).toBe(before);
  }
  const command: Extract<WorkbookCommand, {kind: "cells.borders"}> = {kind: "cells.borders", sheetId: "sheet-1", writes: [{row: 0, col: 0, side: "top", style: {}}]};
  expect(await runtime.execute({...command, writes: [...command.writes, ...command.writes, ...command.writes]})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(await runtime.execute({kind: "workbook.batch", commands: [command, {kind: "sheet.delete", sheetId: "sheet-1"}]}))
    .toMatchObject({status: "rejected", code: "lastVisibleSheet"});
  expect(runtime.read().state).toBe(before); expect(notifications).toBe(0);
});
