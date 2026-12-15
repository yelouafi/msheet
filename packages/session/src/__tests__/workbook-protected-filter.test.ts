import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {createWorkbookSession,loadWorkbookSession} from "../workbook-session";
import {getWorkbookFilterHeadersReadModel} from "../workbook-filter-source";
import {getWorkbookFilterMenuReadModel, createWorkbookTableFilterSelectionCommand, createWorkbookTableFilterConditionCommand} from "../workbook-table-filter-menu";
import {getWorkbookFilterColorsReadModel} from "../workbook-table-filter-colors";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
async function setup(table: boolean, autoFilter: boolean, sort: boolean, unlocked = true) {
  const session = createWorkbookSession({rows: 10, cols: 4}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Kind"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "B"}, {row: 1, col: 1, input: "30"},
    {row: 2, col: 0, input: "A"}, {row: 2, col: 1, input: "10"},
    {row: 3, col: 0, input: "C"}, {row: 3, col: 1, input: "20"}]});
  if (unlocked) await session.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 1, col: 0}, end: range.end}], format: {locked: false, bgColor: "#ff0000"}});
  if (unlocked) await session.execute({kind:"cells.format",sheetId,writes:[{row:2,col:0,format:{bgColor:"#0000ff"}}]});
  if (table) await session.execute({kind: "table.create", sheetId, start: range.start, end: range.end});
  else await session.execute({kind: "filter.set", target: {kind: "range", sheetId}, range, criteria: {}});
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...defaults, autoFilter, sort}}});
  return session;
}
it("separates filtering, value/color sorting and command builders for tables and range filters", async () => {
  for (const table of [false, true]) for (const autoFilter of [false, true]) for (const sort of [false, true]) {
    const s = await setup(table, autoFilter, sort), before = s.snapshot(), headers = getWorkbookFilterHeadersReadModel(before);
    expect(headers).toHaveLength(2);
    expect(headers.map(h => [h.enabled, h.filterEnabled, h.sortEnabled])).toEqual([[autoFilter || sort, autoFilter, sort], [autoFilter || sort, autoFilter, sort]]);
    const menu = getWorkbookFilterMenuReadModel(before, headers[0].target);
    expect(menu.status).toBe("available"); if (menu.status !== "available") throw Error("Missing menu");
    expect(!!createWorkbookTableFilterSelectionCommand(menu, [menu.options[0].key])).toBe(autoFilter);
    expect(!!createWorkbookTableFilterConditionCommand(menu, {firstCondition: {operator: "equals", value: "A"}, secondCondition: {operator: "chooseOne", value: ""}, relation: "and"})).toBe(autoFilter);
    const colors = getWorkbookFilterColorsReadModel(before, headers[0].target);
    expect(colors.status).toBe("available"); if (colors.status !== "available") throw Error("Missing colors");
    expect(colors.options.length).toBeGreaterThan(0);
    expect(colors.options.map(o => [o.filterEnabled, o.sortEnabled])).toEqual(colors.options.map(() => [autoFilter, sort]));
    expect(s.snapshot()).toBe(before);
    if (autoFilter) {
      expect((await s.execute({...headers[0].clearCommand, criterion: {type: "equals", value: "A"}})).status).toBe("committed");
      expect(s.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({1: true, 3: true});
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
      await s.redo(); expect(s.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({1: true, 3: true});
      await s.execute(getWorkbookFilterHeadersReadModel(s.snapshot())[0].clearCommand);
      expect(s.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({});
      const fresh=getWorkbookFilterColorsReadModel(s.snapshot(),headers[0].target);
      if(fresh.status!=="available")throw Error("Missing colors");
      const blue=fresh.options.find(o=>o.target==="bgColor"&&o.color==="#0000ff")!;
      const unfiltered=s.snapshot().workbook.document();
      expect((await s.execute(blue.filterCommand)).status).toBe("committed");
      expect(s.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({1:true,3:true});
      await s.undo();expect(s.snapshot().workbook.document()).toEqual(unfiltered);
    }
    if (sort) {
      expect((await s.execute(getWorkbookFilterHeadersReadModel(s.snapshot())[0].sortOptions[0].command)).status).toBe("committed");
      expect([0,1,2,3].map(row => s.snapshot().workbook.cell(sheetId, {row,col:0})?.value)).toEqual(["Kind","A","B","C"]);
      const fresh=getWorkbookFilterColorsReadModel(s.snapshot(),headers[0].target);
      if(fresh.status!=="available")throw Error("Missing colors");
      const red=fresh.options.find(o=>o.target==="bgColor"&&o.color==="#ff0000")!;
      const sorted=s.snapshot().workbook.document();
      expect((await s.execute(red.sortCommand)).status).toBe("committed");
      expect([1,2,3].map(row=>s.snapshot().workbook.cell(sheetId,{row,col:0})?.value)).toEqual(["B","C","A"]);
      await s.undo();expect(s.snapshot().workbook.document()).toEqual(sorted);
    }
    s.dispose();
  }
});
it("keeps criteria available with a locked body, and rechecks policy changes queued before captured commands", async () => {
  for (const table of [false,true]) {
    const s = await setup(table,true,true,false), h = getWorkbookFilterHeadersReadModel(s.snapshot())[0];
    expect(h).toMatchObject({enabled:true,filterEnabled:true,sortEnabled:false,sortProtection:"worksheetProtected"});
    const before = s.snapshot();
    expect(await s.execute(h.sortOptions[0].command)).toMatchObject({status:"rejected",code:"worksheetProtected"});
    expect(s.snapshot()).toBe(before);
    await s.execute({kind:"sheet.unprotect",sheetId});
    const captured = getWorkbookFilterHeadersReadModel(s.snapshot())[0];
    const protect = s.execute({kind:"sheet.protect",sheetId,definition:{permissions:defaults}});
    const apply = s.execute({...captured.clearCommand,criterion:{type:"equals",value:"A"}});
    await protect; const protectedState = s.snapshot();
    expect((await apply).status).toBe("rejected"); expect(s.snapshot()).toBe(protectedState);
    await s.undo(); expect(s.snapshot().workbook.sheet(sheetId).protection).toBeUndefined();
    s.dispose();
  }
});

it("keeps filtering available when sort inspection exceeds its budget and excludes locked headers/totals", async () => {
  const s=await setup(false,true,true);
  const doc=JSON.parse(JSON.stringify(s.snapshot().workbook.document()));
  const loaded=loadWorkbookSession(doc,{calculationLimits:{maxCellReads:2}},()=>{});
  expect(loaded.status).toBe("loaded");if(loaded.status!=="loaded")throw Error(loaded.message);
  try{expect(getWorkbookFilterHeadersReadModel(loaded.session.snapshot())[0]).toMatchObject({enabled:true,filterEnabled:true,sortEnabled:false,sortProtection:"calculationLimit"});}finally{loaded.session.dispose();}
  await s.execute({kind:"sheet.unprotect",sheetId});
  await s.execute({kind:"filter.set",target:{kind:"range",sheetId},hasTotals:true,criteria:{}});
  await s.execute({kind:"cells.formatRanges",sheetId,ranges:[{start:{row:3,col:0},end:{row:3,col:1}}],format:{locked:true}});
  await s.execute({kind:"sheet.protect",sheetId,definition:{permissions:{...defaults,sort:true}}});
  const header=getWorkbookFilterHeadersReadModel(s.snapshot())[0];expect(header.sortEnabled).toBe(true);
  expect((await s.execute(header.sortOptions[0].command)).status).toBe("committed");
  expect([0,1,2,3].map(row=>s.snapshot().workbook.cell(sheetId,{row,col:0})?.value)).toEqual(["Kind","A","B","C"]);
  expect(s.snapshot().workbook.cell(sheetId,{row:3,col:0})?.format?.locked).toBe(true);s.dispose();
});
