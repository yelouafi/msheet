import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookTextToColumnsAvailability, getWorkbookTextToColumnsDisabledReason} from "../workbook-text-to-columns";
import {getWorkbookToolbarFilterReadModel} from "../workbook-toolbar-filter";
import {getWorkbookObjectDuplicationDisabledReason} from "../workbook-object-duplication";
import {getWorkbookCommandCatalogReadModel} from "../workbook-command-catalog";

const sheetId = "sheet-1";

it("says why Text to Columns is unavailable, with its dialog's codes, and clears the reason once the source is valid", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    const reason = () => [getWorkbookTextToColumnsDisabledReason(session.snapshot()), getWorkbookTextToColumnsAvailability(session.snapshot())];
    await session.pasteText("a,b\tx\nc,d\ty");
    session.goTo("A1:B2"); expect(reason()).toEqual(["multipleColumns", false]);
    session.goTo("D1:D2"); expect(reason()).toEqual(["emptySource", false]);
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 1, col: 0}, end: {row: 1, col: 0}}]});
    expect(reason()).toEqual(["invalidSelection", false]);
    session.goTo("A1:A2"); expect(reason()).toEqual([null, true]);
    session.beginEdit("draft"); expect(reason()).toEqual(["editing", false]);
    session.cancelEdit();
    await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 4, col: 0}, end: {row: 5, col: 0}}, mode: "all", coveredContent: "reject"});
    session.goTo("A5:A6"); expect(reason()).toEqual(["mergedCells", false]);
  } finally {session.dispose();}
});

it("says why Create filter is unavailable and carries the reason into the command catalog", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    const filter = () => getWorkbookToolbarFilterReadModel(session.snapshot()).primary;
    const catalog = () => getWorkbookCommandCatalogReadModel(session.snapshot()).items.find(item => item.id === "create-filter");
    session.goTo("C3"); expect([filter().enabled, filter().disabledReason]).toEqual([false, "noRange"]);
    expect(catalog()).toMatchObject({enabled: false, disabledReason: "noRange"});
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}, {start: {row: 0, col: 2}, end: {row: 1, col: 2}}]});
    expect(filter().disabledReason).toBe("multipleRanges");
    await session.pasteText("Name\tQty\nTea\t2");
    session.goTo("A1"); expect([filter().enabled, filter().disabledReason]).toEqual([true, null]);
    expect(catalog()?.disabledReason).toBeUndefined();
    session.beginEdit("draft"); expect(filter().disabledReason).toBe("editing"); session.cancelEdit();
    await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {
      formatCells: false, formatRows: false, formatColumns: false, insertRows: false, insertColumns: false, deleteRows: false, deleteColumns: false,
      insertHyperlinks: false, sort: false, autoFilter: false, pivotTables: false, editObjects: false, selectLockedCells: true, selectUnlockedCells: true, editScenarios: false}}});
    expect([filter().enabled, filter().disabledReason]).toEqual([false, "protected"]);
  } finally {session.dispose();}
});

it("says why Duplicate object is unavailable: no object selected, none for a selected image, then sheet protection", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    expect(getWorkbookObjectDuplicationDisabledReason(session.snapshot())).toBe("noObject");
    await session.execute({kind: "image.create", definition: {sheetId, name: "Logo", zIndex: 1,
      anchor: {cell: {row: 2, col: 2}, offsetX: 0, offsetY: 0, width: 120, height: 80}, image: {contentType: "image/png", data: "AQ=="}}});
    session.selectSheetObject("object-1");
    expect(getWorkbookObjectDuplicationDisabledReason(session.snapshot())).toBeNull();
    await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {
      formatCells: false, formatRows: false, formatColumns: false, insertRows: false, insertColumns: false, deleteRows: false, deleteColumns: false,
      insertHyperlinks: false, sort: false, autoFilter: false, pivotTables: false, editObjects: false, selectLockedCells: true, selectUnlockedCells: true, editScenarios: false}}});
    session.selectSheetObject("object-1");
    expect(getWorkbookObjectDuplicationDisabledReason(session.snapshot())).toBe("protected");
  } finally {session.dispose();}
});
