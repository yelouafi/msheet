import { getNamedRangeStorageKey } from "@msheet/core/named-ranges";
import { expect, it } from "vitest";
import { createWorkbookRuntime } from "../index";
const sheetId = "sheet-1";

it("resolves ordered exact static areas on one captured snapshot across sheets", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other tab"});
  expect((await runtime.execute({kind: "name.setFormula", name: "Areas", sheetId, baseCell: {row: 0, col: 0},
    refersTo: "=('Other tab'!$C$6:$B$5,Sheet1!$A$1:$A$2,'Other tab'!$C$6:$B$5)"})).status).toBe("committed");
  const before = runtime.snapshot(), resolved = before.staticNamedReference(sheetId, "areas");
  expect(resolved).toEqual({status: "resolved", areas: [
    {sheetId: "sheet-2", range: {start: {row: 4, col: 1}, end: {row: 5, col: 2}}},
    {sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}},
    {sheetId: "sheet-2", range: {start: {row: 4, col: 1}, end: {row: 5, col: 2}}},
  ]});
  expect(Object.isFrozen(resolved)).toBe(true);
  if (resolved.status !== "resolved") throw Error("Expected static reference");
  expect(Object.isFrozen(resolved.areas[0].range.start)).toBe(true);
  await runtime.execute({kind: "name.setRange", name: "Areas", sheetId, start: {row: 3, col: 3}});
  expect(before.staticNamedReference(sheetId, "Areas")).toEqual(resolved);
  expect(runtime.snapshot().staticNamedReference(sheetId, "Areas")).toEqual({status: "resolved", areas: [
    {sheetId, range: {start: {row: 3, col: 3}, end: {row: 3, col: 3}}},
  ]});
});

it("honors worksheet scope and reports missing, deleted, and computed references", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  await runtime.execute({kind: "name.setRange", name: "Choice", sheetId, start: {row: 1, col: 1}});
  await runtime.execute({kind: "name.setRange", name: "Choice", sheetId: "sheet-2", start: {row: 2, col: 2}, scope: {kind: "worksheet", sheetId: "sheet-2"}});
  expect(runtime.snapshot().staticNamedReference("sheet-2", "Choice")).toMatchObject({status: "resolved", areas: [{sheetId: "sheet-2"}]});
  expect(runtime.snapshot().staticNamedReference(sheetId, "Missing")).toEqual({status: "unresolved", reason: "missingName"});
  expect(runtime.snapshot().staticNamedReference("missing", "Choice")).toEqual({status: "unresolved", reason: "missingSheet"});
  for (const refersTo of ["=A1", "=1+2", "=Choice"]) {
    await runtime.execute({kind: "name.setFormula", name: "Formula", sheetId, baseCell: {row: 0, col: 0}, refersTo});
    expect(runtime.snapshot().staticNamedReference(sheetId, "Formula")).toEqual({status: "unresolved", reason: "notStaticReference"});
  }
  await runtime.execute({kind: "name.setFormula", name: "Formula", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=(Sheet1!$A$1,Missing!$A$1)"});
  expect(runtime.snapshot().staticNamedReference(sheetId, "Formula")).toEqual({status: "unresolved", reason: "missingSheet"});
  await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 1, count: 1});
  expect(runtime.snapshot().staticNamedReference(sheetId, "Choice")).toEqual({status: "unresolved", reason: "deletedReference"});
});

it("resolves compact logical references without materializing their cells", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  expect((await runtime.execute({kind: "name.setFormula", name: "Huge", sheetId, baseCell: {row: 0, col: 0},
    refersTo: "=Sheet1!$A$1:$A$1000000000"})).status).toBe("committed");
  expect(runtime.snapshot().staticNamedReference(sheetId, "Huge")).toEqual({status: "resolved", areas: [
    {sheetId, range: {start: {row: 0, col: 0}, end: {row: 999999999, col: 0}}},
  ]});
});

it("does not substitute the current template for caller-bound name semantics", async () => {
  const {resolveStaticNamedReference} = await import("../features/static-named-reference");
  const {createCalculationBudget, resolveCalculationLimits} = await import("../model/calculation-limits");
  expect(resolveStaticNamedReference({[getNamedRangeStorageKey("Bound")]: {name: "Bound", sheetId, start: {row: 0, col: 0}, end: {row: 0, col: 0},
    baseCell: {row: 0, col: 0}, refersTo: "=Sheet1!$A$1", formulaBindings: []}}, {[sheetId]: {name: "Sheet1"}}, sheetId, "Bound",
    createCalculationBudget(resolveCalculationLimits()))).toEqual({status: "unresolved", reason: "notStaticReference"});
});
