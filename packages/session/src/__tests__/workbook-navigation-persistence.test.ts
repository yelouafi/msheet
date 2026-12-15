import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession, loadPreparedWorkbookSession} from "../workbook-session";
import {prepareWorkbookLoad} from "@msheet/workbook-runtime";

const selection = (row: number, col: number) => ({activeCell: {row, col}, ranges: [{start: {row, col}, end: {row: row + 1, col: col + 1}}]});

it("restores active/inactive selections before the first snapshot without touching content or history", async () => {
  const source = createWorkbookSession({rows: 100, cols: 30}, () => {});
  try {
    source.select("sheet-1", selection(4, 3));
    expect((await source.createSheet("Sheet2")).status).toBe("committed");
    source.select("sheet-2", selection(79, 12));
    const document = source.snapshot().workbook.document(), navigation = source.captureNavigation();
    expect(Object.isFrozen(navigation)).toBe(true);
    expect(Object.keys(navigation.selections)).toHaveLength(2);
    const prepared = await prepareWorkbookLoad(document, {});
    expect(prepared.status).toBe("prepared"); if (prepared.status !== "prepared") throw Error(prepared.message);
    const loads = [loadWorkbookSession(document, {}, () => {}, navigation), loadPreparedWorkbookSession(prepared.prepared, {}, () => {}, navigation)];
    for (const loaded of loads) {
      expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
      const session = loaded.session;
      try {
        expect(session.snapshot().activeSheetId).toBe("sheet-2");
        expect(session.snapshot().selection).toEqual(selection(79, 12));
        expect(session.snapshot().history).toMatchObject({undoDepth:0, redoDepth:0});
        const before = session.snapshot().workbook, history = session.snapshot().history;
        session.activateSheet("sheet-1"); expect(session.snapshot().selection).toEqual(selection(4, 3));
        session.navigate("down"); session.activateSheet("sheet-2");
        expect(session.snapshot().workbook).toBe(before);
        expect(session.snapshot().workbook.document()).toEqual(document);
        expect(session.snapshot().history).toEqual(history);
        expect(session.snapshot().editing).toBeNull(); expect(session.snapshot().clipboard).toBeNull();
      } finally {session.dispose();}
    }
  } finally {source.dispose();}
});

it("captures inactive rebase and undo/redo positions rather than a host's stale active-sheet cache", async () => {
  const session = createWorkbookSession({rows:100,cols:30}, () => {});
  try {
    session.select("sheet-1", selection(79,12)); await session.createSheet("Other");
    expect((await session.execute({kind:"sheet.spliceAxis",sheetId:"sheet-1",axis:"row",operation:"delete",index:0,count:10})).status).toBe("committed");
    expect(session.captureNavigation().selections['sheet-1'].activeCell).toEqual({row:69,col:12});
    await session.undo(); expect(session.captureNavigation().selections['sheet-1'].activeCell).toEqual({row:79,col:12});
    await session.redo(); expect(session.captureNavigation().selections['sheet-1'].activeCell).toEqual({row:69,col:12});
  } finally {session.dispose();}
});

it.each([null, 3, [], {activeSheetId:"deleted",selections:{"sheet-1":{activeCell:{row:-1,col:NaN},ranges:[]}}}])("falls back safely from corrupt navigation %j", input => {
  const session = createWorkbookSession({rows:10,cols:10}, () => {}, input);
  try {expect(session.snapshot()).toMatchObject({activeSheetId:"sheet-1",selection:{activeCell:{row:0,col:0}}});}
  finally {session.dispose();}
});

it("clamps stale dimensions, fixes invalid range membership, retains hidden memory and drops deleted IDs", async () => {
  const source = createWorkbookSession({rows:10,cols:10}, () => {});
  try {
    await source.createSheet("Other");
    await source.execute({kind:"sheet.setVisibility",sheetId:"sheet-1",visibility:"hidden"});
    const loaded = loadWorkbookSession(source.snapshot().workbook.document(), {}, () => {}, {activeSheetId:"sheet-1", selections:{
      "sheet-1": selection(79,12), "sheet-2":{activeCell:{row:8,col:8},ranges:[{start:{row:0,col:0},end:{row:1,col:1}}]}, deleted:selection(2,2),
    }});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const session = loaded.session;
      expect(session.snapshot().activeSheetId).toBe("sheet-2");
      expect(session.snapshot().selection).toEqual({activeCell:{row:8,col:8},ranges:[{start:{row:8,col:8},end:{row:8,col:8}}]});
      expect(Object.keys(session.captureNavigation().selections).sort()).toEqual(["sheet-1","sheet-2"]);
      await session.execute({kind:"sheet.setVisibility",sheetId:"sheet-1",visibility:"visible"}); session.activateSheet("sheet-1");
      expect(session.snapshot().selection.activeCell).toEqual({row:9,col:9});
      await session.execute({kind:"sheet.rename",sheetId:"sheet-1",name:"Renamed"});
      expect(session.captureNavigation().selections['sheet-1'].activeCell).toEqual({row:9,col:9});
    } finally {loaded.session.dispose();}
  } finally {source.dispose();}
});
