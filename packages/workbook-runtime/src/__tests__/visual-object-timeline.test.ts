import { expect, it } from "vitest";
import type { SheetObject } from "@msheet/core/types";
import { createWorkbookRuntime, loadWorkbookRuntime } from "../index";
const sheetId = "sheet-1";
function header(step: number) {
  return {sheetId, name: `Object ${step}`, zIndex: step,
    anchor: {cell: {row: step % 8, col: 0}, offsetX: step - 20, offsetY: 0, width: 100 + step, height: 100}};
}

it("matches an independent object catalog across mixed edits, shared allocation, history and reload", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  expect((await runtime.execute({kind: "outline.create", sheetId, axis: "row", start: 1, end: 2, collapsed: false})).status).toBe("committed");
  let nextId = 2, seed = 491, expected: Record<string, SheetObject> = {};
  const retained: {snapshot: ReturnType<typeof runtime.snapshot>; expected: Record<string, SheetObject>}[] = [];
  for (let step = 0; step < 60; step++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const ids = Object.keys(expected), operation = ids.length ? seed % 3 : 0;
    const id = operation === 0 ? `object-${nextId++}` : ids[(seed >>> 8) % ids.length];
    const kind = operation === 0 ? (seed & 8 ? "image" : "chart") : expected[id].kind;
    const before = runtime.snapshot(), previous = expected;
    expected = {...expected};
    const common = header(step);
    const definition = kind === "image" ? {...common, image: {contentType: "image/png" as const, data: "AQ==", title: `Image ${step}`}}
      : {...common, chart: {title: `Chart ${step}`, showLegend: Boolean(step % 2)}};
    let outcome;
    if (operation === 2) {
      delete expected[id];
      outcome = await runtime.execute(kind === "image" ? {kind: "image.delete", objectIds: [id]} : {kind: "chart.delete", objectIds: [id]});
    } else if ("image" in definition) {
      expected[id] = {...definition, id, kind: "image"};
      outcome = await runtime.execute(operation === 0 ? {kind: "image.create", definition} : {kind: "image.update", objectId: id, definition});
    } else {
      expected[id] = {...definition, id, kind: "chart"};
      outcome = await runtime.execute(operation === 0 ? {kind: "chart.create", definition} : {kind: "chart.update", objectId: id, definition});
    }
    expect(outcome.status).toBe("committed");
    const after = runtime.snapshot().document();
    expect(after.sheetObjects).toEqual(expected);
    expect(before.document().sheetObjects).toEqual(previous);
    const loaded = loadWorkbookRuntime(after, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded" || outcome.status !== "committed") throw new Error("Expected load and commit");
    expect(loaded.runtime.snapshot().document()).toEqual(after);
    await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    retained.push({snapshot: runtime.snapshot(), expected});
  }
  for (const item of retained) expect(item.snapshot.document().sheetObjects).toEqual(item.expected);
});

it("allows edits and deletion at identity exhaustion without reusing an imported object identity", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  const doc = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  const id = `object-${Number.MAX_SAFE_INTEGER - 1}`;
  doc.sheetObjects[id] = {...header(0), id, kind: "chart", chart: {title: "Imported"}};
  const loaded = loadWorkbookRuntime(doc, {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected load");
  const before = loaded.runtime.snapshot();
  expect(await loaded.runtime.execute({kind: "chart.create", definition: {...header(1), chart: {}}})).toMatchObject({status: "rejected", code: "identityExhausted"});
  expect(loaded.runtime.snapshot()).toBe(before);
  expect((await loaded.runtime.execute({kind: "chart.update", objectId: id, definition: {...header(2), chart: {title: "Updated"}}})).status).toBe("committed");
  expect((await loaded.runtime.execute({kind: "chart.delete", objectIds: [id]})).status).toBe("committed");
  expect(await loaded.runtime.execute({kind: "chart.create", definition: {...header(3), chart: {}}})).toMatchObject({status: "rejected", code: "identityExhausted"});
});
