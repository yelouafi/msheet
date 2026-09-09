import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1", tableId = "table-1";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Derived"},
    {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"},
  ]});
  await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  return runtime;
}
it("keeps raw writes explicit while ordinary edits publish the inferred column atomically", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "=A3*2"}]});
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormula).toBeUndefined();
    let publications = 0;
    const observed: ReturnType<typeof runtime.snapshot>[] = [];
    runtime.subscribe(() => {
      publications++;
      observed.push(runtime.snapshot());
    });
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 2, col: 1, input: "=A3*3"})).status).toBe("committed");
    expect(publications).toBe(1);
    expect(observed[0].tables[tableId].columns[1].calculatedFormula).toBe("=A2*3");
    expect(observed[0].cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 6});
    expect(observed[0].cell(sheetId, {row: 2, col: 1})?.value).toEqual({kind: "number", value: 9});
  } finally {runtime.dispose();}
});
it("fills new calculated followers while preserving the triggering edit as an override", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "=A2*2"});
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 1, input: "99"}]});
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 3, col: 0, input: "4"})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 8});
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 4, col: 1, input: "77"})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 1})?.value).toEqual({kind: "number", value: 77});
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormulaOverrides).toEqual({4: true});
  } finally {runtime.dispose();}
});
it("declines growth into a merged range while retaining the ordinary cell edit", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "cells.merge", sheetId, range: {start: {row: 3, col: 0}, end: {row: 3, col: 1}}, mode: "all", coveredContent: "reject"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 3, col: 0, input: "Outside"})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].range.end).toEqual({row: 2, col: 1});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})?.input).toBe("Outside");
  } finally {runtime.dispose();}
});
it("rolls back growth and input together when final data validation rejects", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 3, col: 0}, end: {row: 3, col: 0}}], condition: {kind: "customFormula", formula: "=FALSE", formulaAnchor: {row: 3, col: 0}}, allowBlank: false, invalidBehavior: "reject",
    }});
    const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
    expect(await runtime.execute({kind: "cells.edit", sheetId, row: 3, col: 0, input: "4"})).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  } finally {runtime.dispose();}
});
it("honors protected editable cells without inferring writes to locked table peers", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 1, format: {locked: false}}]});
    await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}});
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 2, col: 1, input: "=A3*2"})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormula).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.input ?? "").toBe("");
    expect(await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "4"})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  } finally {runtime.dispose();}
});

it("cancels scheduled column inference without publishing its preliminary cell write", async () => {
  let armed = false, release!: () => void, reached!: () => void;
  const pause = new Promise<void>(resolve => {release = resolve;});
  const checkpoint = new Promise<void>(resolve => {reached = resolve;});
  const runtime = createWorkbookRuntime({rows: 500, cols: 4, preparationScheduler: async () => {
    if (armed) {reached(); await pause;}
  }}, () => {});
  try {
    await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 399, col: 0}});
    const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
    armed = true;
    const command = {kind: "cells.edit" as const, sheetId, expectedRevision: before.revision, row: 1, col: 0, input: "=1"};
    const pending = runtime.execute(command);
    await checkpoint;
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
    expect(runtime.cancelPendingCommands()).toBe(true);
    expect(await pending).toMatchObject({status: "rejected", code: "canceled"});
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
    armed = false; release();
    expect((await runtime.execute(command)).status).toBe("committed");
    expect(publications).toBe(1);
    expect(runtime.snapshot().cell(sheetId, {row: 399, col: 0})?.value).toEqual({kind: "number", value: 1});
  } finally {release(); runtime.dispose();}
});
