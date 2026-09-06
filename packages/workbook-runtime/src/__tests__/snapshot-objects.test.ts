import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { createWorkbookSnapshot } from "../create-workbook-snapshot";
import { createFormulaEnvironment } from "../formula-environment";
import { resolveCalculationLimits } from "../model/calculation-limits";
const header = {sheetId: "sheet-1", name: "Chart", zIndex: 2, anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 100, height: 100}};

it("reads owned object metadata in stable stacking order independently of later moves and deletion", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Second"});
  await runtime.execute({kind: "chart.create", definition: {...header, chart: {title: "First"}}});
  await runtime.execute({kind: "image.create", definition: {...header, zIndex: 1, image: {contentType: "image/png", data: "AQ=="}}});
  await runtime.execute({kind: "chart.create", definition: {...header, chart: {title: "Third"}}});
  const before = runtime.snapshot(), list = before.objects("sheet-1");
  expect(list.map(object => object.id)).toEqual(["object-2", "object-1", "object-3"]);
  expect(before.objects("sheet-2")).toEqual([]);
  expect(before.object("object-2")).toBe(list[0]);
  expect(before.object("__proto__")).toBeUndefined(); expect(before.object("missing")).toBeUndefined();
  expect(() => before.objects("missing")).toThrow(RangeError);
  expect(Object.isFrozen(list)).toBe(true);
  expect(Reflect.set(list[0].anchor.cell, "row", 9)).toBe(false);
  expect(Reflect.set(list[0], "sheetId", "sheet-2")).toBe(false);
  const moved = await runtime.execute({kind: "image.update", objectId: "object-2", definition: {...header, sheetId: "sheet-2", zIndex: 1, image: {contentType: "image/png", data: "Ag=="}}});
  expect(moved.status).toBe("committed");
  expect(runtime.snapshot().objects("sheet-1").map(object => object.id)).toEqual(["object-1", "object-3"]);
  expect(runtime.snapshot().objects("sheet-2").map(object => object.id)).toEqual(["object-2"]);
  expect(before.objects("sheet-1")).toEqual(list);
  const deleted = await runtime.execute({kind: "image.delete", objectIds: ["object-2"]});
  expect(runtime.snapshot().object("object-2")).toBeUndefined(); expect(before.object("object-2")).toBe(list[0]);
  if (deleted.status !== "committed" || moved.status !== "committed") throw new Error("Expected commits");
  await runtime.restore(deleted.commit.history, "undo"); await runtime.restore(moved.commit.history, "undo");
  expect(runtime.snapshot().objects("sheet-1")).toEqual(list);
});

it("bounds enumeration and sorting without affecting direct reads or later commands", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  for (let index = 0; index < 3; index++) await runtime.execute({kind: "chart.create", definition: header});
  const version = runtime.read(), registry = createFormulaEnvironment([]);
  for (const limit of [{maxCellReads: 1}, {maxMaterializedCells: 1}, {maxExpressionSteps: 1}]) {
    const snapshot = createWorkbookSnapshot(version, resolveCalculationLimits(limit), registry);
    expect(() => snapshot.objects("sheet-1")).toThrow("Calculation limit");
    expect(snapshot.object("object-1")?.name).toBe("Chart");
    expect(runtime.read()).toBe(version);
  }
  expect((await runtime.execute({kind: "chart.delete", objectIds: ["object-1"]})).status).toBe("committed");
  expect(runtime.snapshot().objects("sheet-1")).toHaveLength(2);
});
