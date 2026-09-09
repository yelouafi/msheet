import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookObjectDuplicationReadModel} from "../workbook-object-duplication";
it("exposes duplication only for an editable selected object below the stacking limit", async () => {
  const session = createWorkbookSession({rows: 20, cols: 12}, () => {});
  try {
    expect(getWorkbookObjectDuplicationReadModel(session.snapshot())).toBeNull();
    const definition = {sheetId: "sheet-1", name: "Chart", zIndex: 1,
      anchor: {cell: {row: 2, col: 2}, offsetX: 0, offsetY: 0, width: 320, height: 180}, chart: {type: "column" as const}};
    expect((await session.execute({kind: "chart.create", definition})).status).toBe("committed");
    session.selectSheetObject("object-1");
    const command = getWorkbookObjectDuplicationReadModel(session.snapshot())?.command;
    expect(command).toEqual({kind: "session.duplicateObject", objectId: "object-1", expectedRevision: session.snapshot().workbook.revision});
    if (!command) throw new Error("Expected duplication");
    expect((await session.execute(command)).status).toBe("committed");
    expect(session.snapshot().workbook.object("object-2")).toMatchObject({name: "Chart Copy"});
    expect(session.snapshot().selectedSheetObjectId).toBe("object-2");
    session.selectSheetObject("object-1");
    await session.execute({kind: "chart.update", objectId: "object-2", definition: {...definition, zIndex: Number.MAX_SAFE_INTEGER}});
    expect(getWorkbookObjectDuplicationReadModel(session.snapshot())?.command).toBeNull();
    await session.execute({kind: "chart.delete", objectIds: ["object-2"]});
    expect(getWorkbookObjectDuplicationReadModel(session.snapshot())?.command).toMatchObject({kind: "session.duplicateObject", objectId: "object-1"});
    await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
    expect(getWorkbookObjectDuplicationReadModel(session.snapshot())?.command).toBeNull();
    session.selectSheetObject(null);
    expect(getWorkbookObjectDuplicationReadModel(session.snapshot())).toBeNull();
  } finally {session.dispose();}
});
it("keeps newer navigation and rejects stale or editing duplication descriptors", async () => {
  const session = createWorkbookSession({rows: 20, cols: 12}, () => {});
  try {
    await session.execute({kind: "image.create", definition: {sheetId: "sheet-1", name: "Logo", zIndex: 1,
      anchor: {cell: {row: 2, col: 2}, offsetX: 0, offsetY: 0, width: 120, height: 80}, image: {contentType: "image/png", data: "AQ=="}}});
    session.selectSheetObject("object-1");
    const captured = getWorkbookObjectDuplicationReadModel(session.snapshot())!.command!;
    const pending = session.execute(captured);
    session.select("sheet-1", {activeCell: {row: 4, col: 0}, ranges: [{start: {row: 4, col: 0}, end: {row: 4, col: 0}}]});
    expect((await pending).status).toBe("committed");
    expect(session.snapshot().selectedSheetObjectId).toBeNull();
    expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 0});
    const before = session.snapshot().workbook.document();
    expect(await session.execute(captured)).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(session.snapshot().workbook.document()).toEqual(before);
    session.selectSheetObject("object-1");
    const editing = getWorkbookObjectDuplicationReadModel(session.snapshot())!.command!;
    session.beginEdit("draft");
    expect(await session.execute(editing)).toMatchObject({status: "rejected", code: "unavailable"});
    expect(session.snapshot().workbook.document()).toEqual(before);
  } finally {session.dispose();}
});
it("disables overflowing duplicate offsets on either axis and recovers at the safe boundary", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, () => {});
  const definition = {sheetId: "sheet-1", name: "Chart", zIndex: 1,
    anchor: {cell: {row: 2, col: 2}, offsetX: 0, offsetY: 0, width: 200, height: 120}, chart: {type: "column" as const}};
  try {
    await session.execute({kind: "chart.create", definition}); session.selectSheetObject("object-1");
    for (const field of ["offsetX", "offsetY"] as const) {
      await session.execute({kind: "chart.update", objectId: "object-1", definition: {...definition,
        anchor: {...definition.anchor, [field]: Number.MAX_SAFE_INTEGER - 12}}});
      expect(getWorkbookObjectDuplicationReadModel(session.snapshot())?.command).toBeNull();
      await session.execute({kind: "chart.update", objectId: "object-1", definition: {...definition,
        anchor: {...definition.anchor, [field]: Number.MAX_SAFE_INTEGER - 24}}});
      expect(getWorkbookObjectDuplicationReadModel(session.snapshot())?.command).not.toBeNull();
    }
  } finally {session.dispose();}
});
