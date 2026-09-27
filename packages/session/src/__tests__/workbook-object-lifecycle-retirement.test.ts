import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookChartInsertionReadModel, getWorkbookObjectDuplicationReadModel} from "../runtime";

it("creates, selects, places, duplicates and deletes the original chart through current commands and exact history", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  const sheetId = "sheet-1";
  try {
    session.selectCell(sheetId, {row: 3, col: 2});
    const insertion = getWorkbookChartInsertionReadModel(session.snapshot());
    if (!insertion.enabled) throw Error("Expected chart insertion");
    // Placement is supplied by the renderer; retain the original fixture geometry.
    const anchor = {cell: {row: 3, col: 2}, offsetX: 12, offsetY: 12, width: 420, height: 260};
    const empty = session.snapshot().workbook.document();
    expect(await session.execute({kind: "session.insertChart", expectedRevision: insertion.expectedRevision,
      definition: {...insertion.definition, anchor}})).toMatchObject({status: "committed"});
    const object = session.snapshot().workbook.object("object-1");
    expect(object).toMatchObject({kind: "chart", sheetId, anchor});
    expect(session.snapshot().selectedSheetObjectId).toBe("object-1");
    expect(session.snapshot().workbook.objects(sheetId)).toEqual([object]);
    const created = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(empty);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(created);

    expect(await session.execute({kind: "session.setChartAnchor", objectId: "object-1", sheetId,
      expectedRevision: session.snapshot().workbook.revision, anchor: {...anchor, offsetX: 48, width: 512}}))
      .toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.object("object-1")).toEqual({...object, anchor: {...anchor, offsetX: 48, width: 512}});
    const placed = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(created);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(placed);

    session.selectSheetObject("object-1");
    const duplicate = getWorkbookObjectDuplicationReadModel(session.snapshot())?.command;
    if (!duplicate) throw Error("Expected duplication command");
    expect(await session.execute(duplicate)).toMatchObject({status: "committed"});
    const duplicatedId = session.snapshot().selectedSheetObjectId;
    expect(duplicatedId).not.toBeNull(); expect(duplicatedId).not.toBe("object-1");
    if (!duplicatedId) throw Error("Expected selected duplicate");
    expect(session.snapshot().workbook.objects(sheetId)).toHaveLength(2);
    const duplicated = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(placed);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(duplicated);

    expect(await session.execute({kind: "chart.delete", objectIds: [duplicatedId]})).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.objects(sheetId).map(object => object.id)).toEqual(["object-1"]);
    const deleted = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.objects(sheetId)).toHaveLength(2);
    expect(session.snapshot().workbook.document()).toEqual(duplicated);
    await session.redo(); expect(session.snapshot().workbook.objects(sheetId).map(object => object.id)).toEqual(["object-1"]);
    expect(session.snapshot().workbook.document()).toEqual(deleted);
  } finally {session.dispose();}
});
