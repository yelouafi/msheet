import {expect, expectTypeOf, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";
const move = {kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId,
  sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: {row: 2, col: 2}} as const;
const write = (row: number, col: number, input: string): Extract<WorkbookCommand, {kind: "cells.write"}> => ({kind: "cells.write", sheetId, writes: [{row, col, input}]});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result.commit;
}
async function history(runtime: WorkbookRuntime, transition: Awaited<ReturnType<typeof commit>>) {
  const before = transition.before.document(), after = transition.after.document();
  expect((await runtime.restore(transition.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before);
  expect((await runtime.restore(transition.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after);} finally {loaded.runtime.dispose();}
}

it("derives move destinations internally and rewrites a transferred self-reference", async () => {
  type Move = Extract<WorkbookCommand, {kind: "range.move"}>;
  expectTypeOf<Extract<keyof Move, "targetWrites" | "targetMetadataPlan">>().toEqualTypeOf<never>();
  const runtime = createWorkbookRuntime({rows: 6, cols: 6}, () => {});
  try {
    await commit(runtime, write(0, 0, "=A1+1"));
    const result = await commit(runtime, {...move, targetStart: {row: 0, col: 1}});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.input).toBe("=B1+1");
    await history(runtime, result);
  } finally {runtime.dispose();}
});

it("moves canonical rich authored cells from the current snapshot", async () => {
  const runtime = createWorkbookRuntime({rows: 6, cols: 6}, () => {});
  const personId = "11111111-1111-4111-8111-111111111111";
  const commentThread = {persons: [{id: personId, displayName: "Ada"}], comments: [{
    id: "22222222-2222-4222-8222-222222222222", personId, createdAt: "2026-08-22T10:00:00.000Z", text: "Review",
    mentions: [{id: "33333333-3333-4333-8333-333333333333", personId, startIndex: 0, length: 3}],
  }]};
  try {
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    try {
      expect(await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {
        align: "center", bold: true, dataBar: {color: "#123456", ratio: 0.5, axisRatio: 0.25,
          axisColor: "#000000", direction: "positive", showValue: true},
      }}]} as unknown as WorkbookCommand)).toMatchObject({status: "rejected", code: "invalidCellFormat"});
      expect(runtime.snapshot()).toBe(before); expect(notify).not.toHaveBeenCalled();
    } finally {stop();}
    await commit(runtime, {kind: "workbook.batch", commands: [write(0, 0, "source"),
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {align: "center", bold: true}}]},
      {kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, hyperlink: {kind: "external", target: "https://example.test"},
        note: {author: "Ada", text: "Review"}, commentThread}]}]});
    const result = await commit(runtime, move);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 2})).toMatchObject({input: "source", format: {align: "center", bold: true},
      hyperlink: {kind: "external", target: "https://example.test"}, note: {author: "Ada", text: "Review"}, commentThread});
    await history(runtime, result);
  } finally {runtime.dispose();}
});

it.each([
  ["negative source", {sourceRange: {start: {row: -1, col: 0}, end: {row: -1, col: 0}}}],
  ["source outside the current grid", {sourceRange: {start: {row: 6, col: 0}, end: {row: 6, col: 0}}}],
  ["negative target", {targetStart: {row: -1, col: 0}}],
  ["non-finite target", {targetStart: {row: Infinity, col: 0}}],
])("rejects a %s coordinate without publishing", async (_label, patch) => {
  const runtime = createWorkbookRuntime({rows: 6, cols: 6}, () => {});
  try {
    await commit(runtime, write(0, 0, "source"));
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    try {
      expect(await runtime.execute({...move, ...patch})).toMatchObject({status: "rejected", code: "invalidRangeMove"});
      expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(before.document());
      expect(notify).not.toHaveBeenCalled();
    } finally {stop();}
  } finally {runtime.dispose();}
});

it("reports a failing move subscriber and completes every remaining subscriber once", async () => {
  const report = vi.fn(), runtime = createWorkbookRuntime({rows: 6, cols: 6}, report);
  try {
    await commit(runtime, write(0, 0, "source"));
    const before = runtime.snapshot(), failure = new Error("listener failed");
    const first = vi.fn(() => {throw failure;}), second = vi.fn(), persist = vi.fn();
    const stops = [runtime.subscribe(first), runtime.subscribe(second), runtime.subscribe(persist)];
    let result;
    try {
      result = await commit(runtime, move);
      expect(runtime.snapshot().revision).toBe(before.revision + 1);
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toBeUndefined();
      expect(runtime.snapshot().cell(sheetId, {row: 2, col: 2})?.input).toBe("source");
      expect(first).toHaveBeenCalledTimes(1); expect(second).toHaveBeenCalledExactlyOnceWith(result);
      expect(persist).toHaveBeenCalledExactlyOnceWith(result); expect(report).toHaveBeenCalledExactlyOnceWith(failure);
    } finally {stops.forEach(stop => stop());}
    await history(runtime, result);
  } finally {runtime.dispose();}
});

it("rebinds an unchanged moved Pivot source with one publication", async () => {
  const runtime = createWorkbookRuntime({rows: 24, cols: 12}, () => {});
  try {
    await preparePivot(runtime);
    const before = runtime.snapshot(), previous = before.document().results.pivots["pivot-1"];
    const notify = vi.fn(), stop = runtime.subscribe(notify);
    let result;
    try {
      result = await commit(runtime, {...move, sourceRange: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, targetStart: {row: 4, col: 3}});
      await Promise.resolve(); await Promise.resolve();
      expect(runtime.snapshot().revision).toBe(before.revision + 1); expect(notify).toHaveBeenCalledTimes(1);
      const document = runtime.snapshot().document(), current = document.results.pivots["pivot-1"];
      expect(document.pivotSources["pivot-source-1"]).toMatchObject({sheetId, range: {start: {row: 4, col: 3}, end: {row: 6, col: 4}}});
      expect(current.sourceSnapshot).toMatchObject({source: {sheetId}, sourceRows: [5, 6]});
      expect(current.layout).toEqual(previous.layout);
      expect(current.resultRevision).toBe(previous.resultRevision);
    } finally {stop();}
    await history(runtime, result);
  } finally {runtime.dispose();}
});

async function preparePivot(runtime: WorkbookRuntime, rowFieldIds: string[] = ["region"]) {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["East", "10"], ["West", "20"]]
      .flatMap((values, row) => values.map((input, col) => ({row, col, input})))});
    await commit(runtime, {kind: "pivot.create", sheetId, name: "Sales", anchor: {row: 12, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
        fieldIds: ["region", "sales"], refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds, columnFieldIds: [], filters: [],
        measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}});
}

it.each(["explicit refresh", "changed records with equal totals", "changed value"] as const)(
  "advances the result revision for %s", async scenario => {
    const runtime = createWorkbookRuntime({rows: 24, cols: 12}, () => {});
    try {
      await preparePivot(runtime, []);
      const before = runtime.snapshot().document().results.pivots["pivot-1"];
      const moved = {...move, sourceRange: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, targetStart: {row: 4, col: 3}};
      const command: WorkbookCommand = scenario === "explicit refresh" ? {kind: "pivot.refresh", pivotIds: ["pivot-1"]}
        : {kind: "workbook.batch", commands: [write(1, 1, scenario === "changed value" ? "11" : "20"),
          ...(scenario === "changed records with equal totals" ? [write(2, 1, "10")] : []), moved]};
      const result = await commit(runtime, command);
      const after = runtime.snapshot().document().results.pivots["pivot-1"];
      expect(after.resultRevision).toBe(before.resultRevision + 1);
      if (scenario === "changed records with equal totals") expect(after.layout).toEqual(before.layout);
      if (scenario !== "explicit refresh") {
        expect(after.sourceSnapshot.records).not.toEqual(before.sourceSnapshot.records);
        expect(after.sourceSnapshot.source).toMatchObject({range: {start: {row: 4, col: 3}, end: {row: 6, col: 4}}});
      }
      await history(runtime, result);
    } finally {runtime.dispose();}
  });
