import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession} from "../workbook-session";
import {getWorkbookFilterReapplyReadModel} from "../runtime";
import {getWorkbookCommandCatalogReadModel} from "../workbook-command-catalog";
import {getWorkbookContextMenuReadModel} from "../workbook-context-menu";

const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};
const rangeTarget = {kind: "range" as const, sheetId, filterId: "default"};
const tableTarget = {kind: "table" as const, sheetId, tableId: "table-1"};
const criteria = {0: {type: "equals" as const, value: "A"}};
const model = (s: WorkbookSession) => getWorkbookFilterReapplyReadModel(s.snapshot());
async function fixture(table = false) {
  const s = createWorkbookSession({rows: 12, cols: 5}, () => {});
  expect((await s.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Kind"}, {row: 1, col: 0, input: "A"}, {row: 2, col: 0, input: "B"},
  ]})).status).toBe("committed");
  if (table) expect((await s.execute({kind: "table.create", sheetId, ...range})).status).toBe("committed");
  expect((await s.execute({kind: "filter.set", target: table ? tableTarget : rangeTarget, ...(table ? {} : {range}), criteria})).status).toBe("committed");
  return s;
}
function surfaces(s: WorkbookSession, reason: "noFilter" | "noCriteria" | "editing" | "protected" | null) {
  const read = model(s);
  expect(read.enabled).toBe(reason === null); expect(read.disabledReason).toBe(reason);
  if (reason) expect(read.command).toBeNull();
  const catalog = getWorkbookCommandCatalogReadModel(s.snapshot()).items.filter(item => item.id === "reapply-filter");
  expect(catalog).toEqual([{id: "reapply-filter", category: "data", enabled: reason === null, command: read.command,
    ...(reason ? {disabledReason: reason} : {})}]);
  const context = getWorkbookContextMenuReadModel(s.snapshot(), "cell").sections.flatMap(section => section.items).filter(item => item.id === "reapplyFilter");
  expect(context).toEqual(reason === "noFilter" ? [] : [{id: "reapplyFilter", enabled: read.enabled, disabledReason: read.disabledReason, command: read.command}]);
}
it("resolves containing range, sole range fallback, and no target outside two ranges", async () => {
  const s = await fixture();
  try {
    s.selectCell(sheetId, {row: 1, col: 0});
    expect(model(s).command).toEqual({kind: "filter.reapply", target: rangeTarget}); surfaces(s, null);
    s.selectCell(sheetId, {row: 8, col: 3});
    expect(model(s).command).toEqual({kind: "filter.reapply", target: rangeTarget}); surfaces(s, null);
    expect((await s.execute({kind: "filter.set", target: {...rangeTarget, filterId: "second"},
      range: {start: {row: 4, col: 0}, end: {row: 6, col: 0}}, criteria})).status).toBe("committed");
    surfaces(s, "noFilter");
    s.selectCell(sheetId, {row: 4, col: 0});
    expect(model(s).command).toEqual({kind: "filter.reapply", target: {...rangeTarget, filterId: "second"}});
    surfaces(s, null);
  } finally {s.dispose();}
});
it("table header body and totals beat a containing range filter", async () => {
  const s = await fixture(true);
  try {
    expect((await s.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).status).toBe("committed");
    expect((await s.execute({kind: "filter.set", target: rangeTarget, range: {...range, end: {row: 4, col: 0}}, criteria})).status).toBe("committed");
    for (const row of [0, 1, 3]) {
      s.selectCell(sheetId, {row, col: 0});
      expect(model(s).command).toEqual({kind: "filter.reapply", target: tableTarget}); surfaces(s, null);
    }
  } finally {s.dispose();}
});
it.each([false, true])("table without criteria blocks sole range fallback (filter retained=%s)", async retained => {
  const s = await fixture(true);
  try {
    expect((await s.execute(retained ? {kind: "filter.set", target: tableTarget, criteria: {}} : {kind: "filter.remove", target: tableTarget})).status).toBe("committed");
    expect((await s.execute({kind: "filter.set", target: rangeTarget, range: {start: {row: 5, col: 0}, end: {row: 7, col: 0}}, criteria})).status).toBe("committed");
    surfaces(s, "noCriteria");
  } finally {s.dispose();}
});
it("publishes no target, inactive, editing and protection states through every surface", async () => {
  const s = createWorkbookSession({rows: 12, cols: 5}, () => {});
  try {
    surfaces(s, "noFilter");
    expect((await s.execute({kind: "filter.set", target: rangeTarget, range, criteria: {}})).status).toBe("committed"); surfaces(s, "noCriteria");
    expect((await s.execute({kind: "filter.set", target: rangeTarget, criteria})).status).toBe("committed");
    s.beginEdit("draft"); surfaces(s, "editing"); s.cancelEdit();
    expect((await s.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...defaults, autoFilter: false}}})).status).toBe("committed"); surfaces(s, "protected");
    await s.undo();
    expect((await s.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...defaults, autoFilter: true}}})).status).toBe("committed"); surfaces(s, null);
    expect((await s.execute(model(s).command!)).status).toBe("unchanged");
  } finally {s.dispose();}
});
it.each([false, true])("exact descriptor executes stale rows with undo/redo and range-only clipboard dismissal (table=%s)", async table => {
  const s = await fixture(table);
  try {
    expect(s.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2: true});
    expect((await s.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "B"}]})).status).toBe("committed");
    expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: 0})?.value).toBe("B");
    expect(s.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2: true});
    s.copySelection(); const before = s.snapshot();
    expect(before.clipboardOverlayVisible).toBe(true);
    const read = model(s);
    expect(read.command).toEqual({kind: "filter.reapply", target: table ? tableTarget : rangeTarget});
    expect((await s.execute(read.command!)).status).toBe("committed");
    expect(s.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({1: true, 2: true});
    expect(s.snapshot().history).toEqual({undoDepth: table ? 5 : 4, redoDepth: 0});
    expect(s.snapshot().clipboardOverlayVisible).toBe(table);
    expect(s.snapshot().clipboard).toEqual(before.clipboard);
    await s.undo(); expect(s.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2: true});
    expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: 0})?.value).toBe("B");
    await s.redo(); expect(s.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({1: true, 2: true});
    const after = s.snapshot();
    expect((await s.execute(model(s).command!)).status).toBe("unchanged");
    expect(s.snapshot().workbook.revision).toBe(table ? 7 : 6);
    expect(s.snapshot().workbook.revision).toBe(after.workbook.revision);
    expect(s.snapshot().history).toEqual({undoDepth: table ? 5 : 4, redoDepth: 0});
    expect(read).toEqual({enabled: true, command: {kind: "filter.reapply", target: table ? tableTarget : rangeTarget}, disabledReason: null});
    expect(Object.isFrozen(read.command?.target)).toBe(true);
  } finally {s.dispose();}
});

it("resolves targets only on the active sheet", async () => {
  const s = await fixture(true);
  try {
    expect((await s.execute({kind: "filter.set", target: rangeTarget, range, criteria})).status).toBe("committed");
    await s.createSheet("Other");
    expect(s.snapshot().activeSheetId).toBe("sheet-2");
    surfaces(s, "noFilter");
  } finally {s.dispose();}
});

it("targets active C1 within selection A1:C3 and changes only the C1 filter snapshot", async () => {
  const s = await fixture();
  try {
    const cTarget = {kind: "range" as const, sheetId, filterId: "c"};
    expect((await s.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 2, input: "Kind"}, {row: 1, col: 2, input: "A"}, {row: 2, col: 2, input: "B"},
    ]})).status).toBe("committed");
    expect((await s.execute({kind: "filter.set", target: cTarget,
      range: {start: {row: 0, col: 2}, end: {row: 2, col: 2}}, criteria: {2: {type: "equals", value: "A"}}})).status).toBe("committed");
    expect((await s.execute({kind: "cells.write", sheetId, writes: [
      {row: 1, col: 0, input: "B"}, {row: 1, col: 2, input: "B"},
    ]})).status).toBe("committed");
    s.select(sheetId, {activeCell: {row: 0, col: 2}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    expect(s.snapshot().selection).toEqual({activeCell: {row: 0, col: 2}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    const before = s.snapshot().workbook.sheet(sheetId).filters;
    expect(Object.keys(before)).toEqual(["default", "c"]);
    expect(before.default.hiddenRows).toEqual({2: true}); expect(before.c.hiddenRows).toEqual({2: true});
    expect(model(s).command).toEqual({kind: "filter.reapply", target: cTarget});
    expect((await s.execute(model(s).command!)).status).toBe("committed");
    const after = s.snapshot().workbook.sheet(sheetId).filters;
    expect(Object.keys(after)).toEqual(["default", "c"]);
    expect(after.default).toEqual(before.default);
    expect(after.c).toEqual({...before.c, hiddenRows: {1: true, 2: true}});
  } finally {s.dispose();}
});

it("returns calculationLimit through the normal rejected filter command path without publication", async () => {
  const seed = createWorkbookSession({rows: 1001, cols: 1}, () => {});
  const document = seed.snapshot().workbook.document(); seed.dispose();
  const loaded = loadWorkbookSession({...document, sheets: {...document.sheets, [sheetId]: {...document.sheets[sheetId],
    filters: {default: {range: {start: {row: 0, col: 0}, end: {row: 1000, col: 0}}, hasHeaders: true, hasTotals: false,
      criteria: {0: {type: "oneOf", values: Array.from({length: 1000}, (_, i) => String(i))}}, hiddenRows: {}}}}}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const s = loaded.session;
  try {
    const before = s.snapshot();
    expect(model(s).enabled).toBe(true);
    expect(await s.execute(model(s).command!)).toMatchObject({status: "rejected", code: "calculationLimit",
      message: "Calculation limit exceeded: maxDependencyEdges"});
    expect(s.snapshot().workbook).toBe(before.workbook);
    expect(s.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
    expect(s.snapshot().pendingCommandCount).toBe(0);
    // Another rejected filter command uses the same result channel, and a
    // subsequent successful command confirms the session queue remains usable.
    expect(await s.execute({kind: "filter.reapply", target: {...rangeTarget, filterId: "missing"}}))
      .toMatchObject({status: "rejected", code: "invalidFilterTarget"});
    expect((await s.execute({kind: "filter.remove", target: rangeTarget})).status).toBe("committed");
    expect(s.snapshot().workbook.sheet(sheetId).filters).toEqual({});
    expect(s.snapshot().history).toEqual({undoDepth: 1, redoDepth: 0});
  } finally {s.dispose();}
});
