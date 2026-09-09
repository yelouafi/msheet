import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

import {normalizeChartSpec} from "@msheet/core/charts";

it("stores, clones, duplicates, and removes chart sheet objects", async () => {
  const f = fixture();
  try {
    const definition = {sheetId, anchor: {cell: {row: 2, col: 3}, offsetX: 16, offsetY: 20, width: 420, height: 260}, name: "Revenue Chart", chart: normalizeChartSpec({title: "Revenue"}), zIndex: 1};
    await f.commit({kind: "chart.create", definition});
    const object = f.runtime.snapshot().document().sheetObjects["object-1"];
    expect(object).toMatchObject({id: "object-1", kind: "chart", name: "Revenue Chart", sheetId,
      anchor: {cell: {row: 2, col: 3}, offsetX: 16, offsetY: 20, width: 420, height: 260}, chart: {title: "Revenue"}, zIndex: 1});
    expect(f.runtime.snapshot().objects(sheetId)).toHaveLength(1);
    await f.commit({kind: "chart.update", objectId: object.id, definition: {...definition, anchor: {...object.anchor, width: 500, height: 300}}});
    const updated = f.runtime.snapshot().document().sheetObjects[object.id];
    expect(updated.anchor).toMatchObject({width: 500, height: 300});
    await f.commit({kind: "object.duplicate", objectId: object.id});
    const duplicate = f.runtime.snapshot().document().sheetObjects["object-2"];
    expect(duplicate).toMatchObject({id: "object-2", name: "Revenue Chart Copy", zIndex: 2});
    expect(duplicate.anchor.offsetX).toBe(40);
    expect(duplicate.anchor.offsetY).toBe(44);
    const snapshot = JSON.parse(JSON.stringify(f.runtime.snapshot().document()));
    const checkpoint = f.runtime.snapshot().document();
    expect(snapshot.sheetObjects[object.id]).toMatchObject({name: "Revenue Chart", anchor: {width: 500, height: 300}});
    const removed = await f.commit({kind: "chart.delete", objectIds: [object.id]});
    expect(removed.status).toBe("committed");
    expect(f.runtime.snapshot().document().sheetObjects[object.id]).toBeUndefined();
    expect((await f.runtime.restore(removed.commit.history, "undo")).status).toBe("committed");
    expect(f.runtime.snapshot().document()).toEqual(checkpoint);
    expect(f.runtime.snapshot().objects(sheetId).map(candidate => candidate.id)).toEqual(["object-1", "object-2"]);
  } finally {f.runtime.dispose();}
});

function fixture() {
  let runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  const load = (document: unknown) => {
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    return loaded.runtime;
  };
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error(JSON.stringify(result));
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = load(JSON.parse(JSON.stringify(after)));
    try {expect(loaded.snapshot().document()).toEqual(after); compareCells(loaded, runtime);} finally {loaded.dispose();}
    return result;
  }
  return {get runtime() {return runtime;}, commit,
    write: (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]}),
    value: (row: number, col: number) => {
      const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
      return value && typeof value === "object" && value.kind === "number" ? value.value : value;
    },
    replace: (document: unknown) => {const replacement = load(document); runtime.dispose(); runtime = replacement;},
  };
}
function compareCells(left: WorkbookRuntime, right: WorkbookRuntime) {
  for (let row = 0; row < 4; row++) for (let col = 0; col < 6; col++) expect(left.snapshot().cell(sheetId, {row, col})).toEqual(right.snapshot().cell(sheetId, {row, col}));
}
