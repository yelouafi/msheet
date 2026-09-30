import { expect, it } from "vitest";
import { createWorkbookRuntime, type WorkbookCommit } from "../index";

it("publishes ordered owned structural effects only for committed edits", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), events: WorkbookCommit[] = [];
  runtime.subscribe(commit => events.push(commit));
  const first = {kind: "sheet.spliceAxis" as const, sheetId: "sheet-1", axis: "row" as const, operation: "insert" as const, index: 2, count: 3};
  const result = await runtime.execute({kind: "workbook.batch", commands: [first, {...first, axis: "column", operation: "delete", index: 4, count: 2}]});
  if (result.status !== "committed") throw new Error("Expected commit");
  expect(events[0]).toBe(result.commit);
  expect(result.commit.structure).toEqual([
    {sheetId: "sheet-1", axis: "row", operation: "insert", index: 2, count: 3},
    {sheetId: "sheet-1", axis: "column", operation: "delete", index: 4, count: 2},
  ]);
  expect(Object.isFrozen(result.commit.structure[0])).toBe(true);
  await runtime.restore(result.commit.history, "undo");
  expect(events[1].structure).toEqual([]);
  const before = runtime.snapshot();
  expect((await runtime.execute({kind: "workbook.batch", commands: [first, {...first, sheetId: "missing"}]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  expect(events).toHaveLength(2);
});

it("publishes lane-specific batch transformations in the same order as the committed cell movement", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1", events: WorkbookCommit[] = [];
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "moves twice"},
      {row: 2, col: 1, input: "outside row lane"}, {row: 4, col: 2, input: "row lane only"}]})).status).toBe("committed");
    runtime.subscribe(commit => events.push(commit));
    const before = runtime.snapshot(), original = before.document();
    const commands = [
      {kind: "range.shiftCells" as const, sheetId, range: {start: {row: 2, col: 2}, end: {row: 2, col: 2}}, axis: "row" as const, operation: "insert" as const},
      {kind: "range.shiftCells" as const, sheetId, range: {start: {row: 3, col: 2}, end: {row: 3, col: 2}}, axis: "column" as const, operation: "insert" as const},
    ];
    const result = await runtime.execute({kind: "workbook.batch", commands});
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    expect(result.commit.structure).toEqual([
      {sheetId, axis: "row", operation: "insert", index: 2, count: 1, lane: {start: 2, end: 2}},
      {sheetId, axis: "column", operation: "insert", index: 2, count: 1, lane: {start: 3, end: 3}},
    ]);
    const after = runtime.snapshot(), committed = after.document();
    expect(after.cell(sheetId, {row: 3, col: 3})?.input).toBe("moves twice");
    expect(after.cell(sheetId, {row: 2, col: 1})?.input).toBe("outside row lane");
    expect(after.cell(sheetId, {row: 5, col: 2})?.input).toBe("row lane only");
    expect(after.cell(sheetId, {row: 2, col: 2})).toBeUndefined();
    expect(after.cell(sheetId, {row: 3, col: 2})).toBeUndefined();
    expect(events).toHaveLength(1);
    expect(Object.isFrozen(result.commit.structure[0].lane)).toBe(true);
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(original); expect(events[1].structure).toEqual([]);
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(committed); expect(events[2].structure).toEqual([]);
    const stable = runtime.snapshot();
    expect((await runtime.execute({kind: "workbook.batch", commands: [...commands,
      {...commands[0], sheetId: "missing"}]})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(stable); expect(events).toHaveLength(3);
    expect(before.document()).toEqual(original);
  } finally {runtime.dispose();}
});
