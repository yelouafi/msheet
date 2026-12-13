import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookStructuralReadModel} from "../workbook-splice-selection";
import type {WorkbookAxisVisibilityCommand} from "../workbook-axis-visibility";
const id = "sheet-1";
const command = (axis: "row" | "column", operation: "hide" | "show"): WorkbookAxisVisibilityCommand =>
  ({kind: "session.setSelectedAxisVisibility", axis, operation});

it.each(["row", "column"] as const)("hides selected %s bands and restores adjacent overrides with exact history", async axis => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  await session.selectHeader(id, {kind: axis, index: 1}); await session.selectHeader(id, {kind: axis, index: 2}, true);
  const before = session.snapshot();
  expect((await session.execute(command(axis, "hide"))).status).toBe("committed");
  const after = session.snapshot(), key = axis === "row" ? "hiddenRows" : "hiddenColumns";
  expect(after.workbook.sheet(id)[key]).toEqual({1: true, 2: true});
  expect(after.selection.activeCell).toEqual(axis === "row" ? {row: 3, col: 0} : {row: 0, col: 3});
  expect(after.selectionFocus.axis).toBe(axis);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect(session.snapshot().selection).toEqual(after.selection);
  expect((await session.execute(command(axis, "show"))).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(id)[key]).toEqual({});
  expect(session.snapshot().selection).toEqual(after.selection); session.dispose();
});

it("uses the active axis entry for cell rectangles and moves backward at the edge", async () => {
  const session = createWorkbookSession({rows: 5, cols: 5}, () => {});
  session.select(id, {activeCell: {row: 4, col: 2}, ranges: [{start: {row: 2, col: 1}, end: {row: 4, col: 3}}]});
  await session.execute(command("row", "hide"));
  expect(session.snapshot().workbook.sheet(id).hiddenRows).toEqual({4: true});
  expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 2});
  expect((await session.execute(command("row", "show"))).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(id).hiddenRows).toEqual({}); session.dispose();
});

it("shows filter-hidden rows while preserving collapsed groups when rows are restored", async () => {
  const session = createWorkbookSession({rows: 8, cols: 6}, () => {});
  await session.pasteText("Label\nkeep\nhide");
  expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}},
    criteria: {0: {type: "oneOf", values: ["hide"]}}})).status).toBe("committed");
  await session.execute({kind: "outline.create", sheetId: id, axis: "row", start: 2, end: 4, collapsed: true});
  session.goTo("A1"); await session.execute(command("row", "hide"));
  expect(session.snapshot().selection.activeCell).toEqual({row: 5, col: 0});
  const before = session.snapshot().workbook.sheet(id);
  session.goTo("A1:F5"); await session.execute(command("row", "show"));
  const after = session.snapshot().workbook.sheet(id);
  expect(after.hiddenRows).toEqual({}); expect(after.filteredRows).toEqual({}); expect(after.rowGroups).toEqual(before.rowGroups);
  session.dispose();
});

it("handles huge collapsed intervals and refuses to hide the final visible row", async () => {
  const session = createWorkbookSession({rows: 1_000_000, cols: 3}, () => {});
  await session.execute({kind: "outline.create", sheetId: id, axis: "row", start: 0, end: 999_998, collapsed: true});
  await session.selectCell(id, {row: 999_999, col: 0});
  const before = session.snapshot();
  expect(getWorkbookStructuralReadModel(before).axes[0].options.find(option => option.operation === "hide")?.enabled).toBe(false);
  expect(await session.execute(command("row", "hide"))).toMatchObject({status: "rejected", code: "invalidAxisVisibilitySelection"});
  expect(session.snapshot()).toBe(before); session.dispose();
});

it("shows sparse manual rows across a huge selected band", async () => {
  const session = createWorkbookSession({rows: 1_000_000, cols: 3}, () => {});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 7, hidden: true}, {index: 800_000, hidden: true}]});
  await session.selectHeader(id, {kind: "all"});
  expect((await session.execute(command("row", "show"))).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(id).hiddenRows).toEqual({}); session.dispose();
});

it("retains newer navigation when visibility was queued and owns the command", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {}), input = command("row", "hide");
  const pending = session.execute(input); Object.assign(input, {axis: "column"}); session.goTo("F6");
  await pending;
  expect(session.snapshot().workbook.sheet(id).hiddenRows).toEqual({0: true});
  expect(session.snapshot().workbook.sheet(id).hiddenColumns).toEqual({});
  expect(session.snapshot().selection.activeCell).toEqual({row: 5, col: 5}); session.dispose();
});

it("does not change history for no-op show or rejected editing and protection", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, () => {}), before = session.snapshot();
  expect((await session.execute(command("row", "show"))).status).toBe("unchanged"); expect(session.snapshot()).toBe(before);
  session.beginEdit(); const editing = session.snapshot();
  expect((await session.execute(command("row", "hide"))).status).toBe("rejected"); expect(session.snapshot()).toBe(editing);
  session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  const protectedSnapshot = session.snapshot();
  expect(getWorkbookStructuralReadModel(protectedSnapshot).axes).toHaveLength(2);
  expect(getWorkbookStructuralReadModel(protectedSnapshot).axes.every(axis => axis.options.filter(option => option.operation === "hide" || option.operation === "show").every(option => !option.enabled))).toBe(true);
  expect((await session.execute(command("row", "hide"))).status).toBe("rejected"); expect(session.snapshot()).toBe(protectedSnapshot); session.dispose();
});

it("rejects over-budget hiding atomically", async () => {
  const session = createWorkbookSession({rows: 1000, cols: 2, calculationLimits: {maxMaterializedCells: 20}}, () => {});
  session.goTo("1:500"); const before = session.snapshot();
  expect(await session.execute(command("row", "hide"))).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(session.snapshot()).toBe(before); session.dispose();
});

it.each([false, true])("Unhide includes filter-only rows with exact history (Select All=%s)", async all => {
  const session = createWorkbookSession({rows: 8, cols: 3}, () => {});
  try {
    await session.pasteText("K\nx\ny\nx");
    expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId: id},
      range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, criteria: {0: {type: "equals", value: "x"}}})).status).toBe("committed");
    if (all) await session.selectHeader(id, {kind: "all"});
    else {await session.selectHeader(id, {kind: "row", index: 1}); await session.selectHeader(id, {kind: "row", index: 3}, true);}
    const before = session.snapshot();
    expect(before.workbook.sheet(id).filteredRows).toEqual({2: true});
    const options = getWorkbookStructuralReadModel(before).axes[0].options;
    expect(options.filter(option => option.operation === "show")).toHaveLength(1);
    expect(options.find(option => option.operation === "show")?.enabled).toBe(true);
    expect((await session.execute(command("row", "show"))).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.sheet(id).filteredRows).toEqual({});
    expect(after.workbook.document().sheets[id].filters?.default.hiddenRows).toEqual({});
    expect(after.workbook.sheet(id).hiddenRows).toEqual({});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});
