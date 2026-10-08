import {expect, it, vi} from "vitest";
import {synchronousPivotComputationExecutor, type PivotComputationExecutor, type ComputePivotResultInput} from "@msheet/pivot";
import {createWorkbookRuntime} from "../index";

it("shares immutable retained Pivot source captures without exposing host mutation authority", async () => {
  const received: ComputePivotResultInput[] = [];
  const executor: PivotComputationExecutor = {acceptsImmutableDataset: true, execute(input, options) {
    received.push(input);
    expect(Object.isFrozen(input.fields)).toBe(true); expect(Object.isFrozen(input.records)).toBe(true);
    expect(() => {input.fields[0].name = "hostile";}).toThrow();
    expect(() => {(input.records[0] as Record<string, unknown>).hostile = "value";}).toThrow();
    return synchronousPivotComputationExecutor.execute(input, options);
  }};
  const runtime = createWorkbookRuntime({rows: 8, cols: 8, pivotComputationExecutor: executor}, () => {}), sheetId = "sheet-1";
  const source = {kind: "range" as const, sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["region"], refreshPolicy: "manual" as const};
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Region"}, {row: 1, col: 0, input: "North"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 3}, source,
      definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "count", sourceFieldId: "region", caption: "Count", summarizeBy: "count"}]}})).status).toBe("committed");
    const before = runtime.snapshot(), cached = before.document().results.pivots["pivot-1"].sourceSnapshot;
    expect(cached.fields[0].name).toBe("Region"); expect(cached.records).toEqual([{region: "North"}]);
    expect(() => {(cached.fields[0] as {name: string}).name = "hostile";}).toThrow();
    expect(() => {(cached.records[0] as Record<string, unknown>).hostile = "value";}).toThrow();
    const listener = vi.fn(), stop = runtime.subscribe(listener);
    try {
      for (let index = 0; index < 20; index++) {
        const retained = runtime.snapshot().document().results.pivots["pivot-1"].sourceSnapshot;
        expect(retained).toBe(cached); expect(retained.fields).toBe(cached.fields); expect(retained.records).toBe(cached.records);
        const preview = before.pivotSource(source);
        expect(preview).toMatchObject({ok: true, rowCount: 1, fields: [{name: "Region"}]});
        expect(preview).not.toHaveProperty("records");
      }
      expect(received).toHaveLength(1); expect(listener).not.toHaveBeenCalled();
      expect(runtime.snapshot()).toBe(before);
      expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "South"}]})).status).toBe("committed");
      const edited = runtime.snapshot();
      expect(edited.document().results.pivots["pivot-1"].sourceSnapshot).toBe(cached);
      expect(received).toHaveLength(1);
      const refreshed = await runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
      expect(refreshed.status).toBe("committed"); if (refreshed.status !== "committed") throw Error(JSON.stringify(refreshed));
      const after = runtime.snapshot(), next = after.document().results.pivots["pivot-1"].sourceSnapshot;
      expect(next).not.toBe(cached); expect(next.records).toEqual([{region: "South"}]);
      expect(cached.records).toEqual([{region: "North"}]); expect(before.document().results.pivots["pivot-1"].sourceSnapshot).toBe(cached);
      expect(received).toHaveLength(2); expect(listener).toHaveBeenCalledTimes(2);
      expect((await runtime.restore(refreshed.commit.history, "undo")).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(edited.document());
      expect((await runtime.restore(refreshed.commit.history, "redo")).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(after.document());
    } finally {stop();}
  } finally {runtime.dispose();}
});
