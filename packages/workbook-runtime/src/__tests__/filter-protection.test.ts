import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import { createWorkbookRuntime, loadWorkbookRuntime, type WorkbookFilterTarget } from "../index";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};
async function fixture(autoFilter: boolean, table = false, existing = true) {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "1"}, {row: 2, col: 0, input: "2"}]});
  if (table) await runtime.execute({kind: "table.create", sheetId, name: "Data", start: range.start, end: range.end});
  const target: WorkbookFilterTarget = table ? {kind: "table", sheetId, tableId: "table-1"} : {kind: "range", sheetId};
  if (existing) await runtime.execute({kind: "filter.set", target, ...(table ? {} : {range}), criteria: {}});
  const doc = JSON.parse(JSON.stringify(runtime.snapshot().document())); doc.sheets[sheetId].protection = {permissions: {...defaults, autoFilter}};
  const loaded = loadWorkbookRuntime(doc, {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected protected load");
  return {runtime: loaded.runtime, target};
}

it("requires AutoFilter permission for existing range and table criteria changes", async () => {
  for (const table of [false, true]) for (const allowed of [false, true]) {
    const {runtime, target} = await fixture(allowed, table), before = runtime.snapshot();
    const outcome = await runtime.execute({kind: "filter.set", target, criteria: {0: {type: "equals", value: 2}}});
    expect(outcome.status).toBe(allowed ? "committed" : "rejected");
    if (!allowed) {expect(runtime.snapshot()).toBe(before); continue;}
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({1: true});
    if (outcome.status !== "committed") throw new Error("Expected commit");
    await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  }
});

it("prevents filter creation, removal and geometry changes even with AutoFilter permission", async () => {
  const {runtime, target} = await fixture(true), before = runtime.snapshot();
  for (const change of [{range: {start: range.start, end: {row: 3, col: 0}}}, {hasHeaders: false}, {hasTotals: true}]) {
    expect(await runtime.execute({kind: "filter.set", target, criteria: {}, ...change})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
  }
  expect((await runtime.execute({kind: "filter.remove", target})).status).toBe("rejected");
  const blank = await fixture(true, false, false);
  expect((await blank.runtime.execute({kind: "filter.set", target: blank.target, range, criteria: {}})).status).toBe("rejected");
  expect((await blank.runtime.execute({kind: "filter.remove", target: blank.target})).status).toBe("unchanged");
  const table = await fixture(true, true);
  expect((await table.runtime.execute({kind: "filter.remove", target: table.target})).status).toBe("rejected");
});

it("rolls back accepted criteria when a later batch member attempts filter removal", async () => {
  const {runtime, target} = await fixture(true), before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "filter.set", target, criteria: {0: {type: "equals", value: 2}}}, {kind: "filter.remove", target},
  ]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
});

it("recognizes empty visible table AutoFilters without retained criteria, while rejecting genuinely absent filters", async () => {
  for (const shown of [true, false]) {
    const original = createWorkbookRuntime({rows:10,cols:2},()=>{});
    await original.execute({kind:"cells.write",sheetId,writes:[{row:0,col:0,input:"Kind"},{row:1,col:0,input:"B"},{row:2,col:0,input:"A"}]});
    await original.execute({kind:"table.create",sheetId,start:range.start,end:range.end});
    const doc = JSON.parse(JSON.stringify(original.snapshot().document()));
    expect(doc.tables["table-1"].filter).toBeUndefined();
    doc.tables["table-1"].style = {...doc.tables["table-1"].style,showFilterButtons:shown};
    doc.sheets[sheetId].protection = {permissions:{...defaults,autoFilter:true}};
    const loaded=loadWorkbookRuntime(doc,{},()=>{}); if(loaded.status!=="loaded")throw Error("Expected load");
    const runtime=loaded.runtime,before=runtime.snapshot(),target={kind:"table" as const,sheetId,tableId:"table-1"};
    expect((await runtime.execute({kind:"filter.set",target,criteria:{0:{type:"equals",value:"A"}}})).status).toBe(shown?"committed":"rejected");
    if(shown){
      expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({1:true});
      expect((await runtime.execute({kind:"filter.set",target,criteria:{}})).status).toBe("committed");
      expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
    }else expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute({kind:"filter.remove",target})).status).toBe(shown?"rejected":"unchanged");
  }
});
