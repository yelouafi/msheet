import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";

// Each Pivot calculation is one computation with the full limits (live, as on load and import), so a refresh of several
// Pivots that each fit is never refused for their total. One Pivot over its own limit still refuses the command.

const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
const source = {kind: "range" as const, sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual" as const};

async function document() {
  const runtime = new WorkbookRuntime({rows: 20, cols: 12}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}]});
  await runtime.execute({kind: "pivot.create", name: "A", sheetId: "sheet-2", anchor: {row: 0, col: 0}, source, definition});
  await runtime.execute({kind: "pivot.create", name: "B", sheetId: "sheet-2", anchor: {row: 0, col: 4}, source, definition});
  return JSON.parse(JSON.stringify(runtime.snapshot().document()));
}
const open = (doc: unknown, maxMaterializedCells: number) => {
  const loaded = WorkbookRuntime.fromDocument(JSON.parse(JSON.stringify(doc)), {calculationLimits: {maxMaterializedCells}}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.status);
  return loaded.runtime;
};

it("commits one edit that refreshes two Pivots which each fit the limit and together exceed it, and the result reloads strictly", async () => {
  const doc = await document();
  const single = open(doc, 80), pair = open(doc, 80);
  expect((await single.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]})).status).toBe("committed");
  // Control: the two calculations really do cost more than the limit together (each is one Pivot of the same shape).
  const cost = open(doc, 60);
  expect(await cost.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect((await pair.execute({kind: "pivot.refresh", pivotIds: ["pivot-1", "pivot-2"]})).status).toBe("committed");
  const reloaded = WorkbookRuntime.fromDocument(JSON.parse(JSON.stringify(pair.snapshot().document())), {calculationLimits: {maxMaterializedCells: 80}}, () => {});
  expect(reloaded.status).toBe("loaded");
});
