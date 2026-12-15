import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridViewport} from "../workbook-grid-viewport";

const viewport = {width:600,height:300,scrollLeft:0,scrollTop:0};
it.each([{scrollLeft:650,scrollTop:1600}, {scrollLeft:0,scrollTop:0}])("retains saved %j through initial 1px geometry and suppresses initial selection reveal", position => {
  const session = createWorkbookSession({rows:100,cols:30}, () => {}, {activeSheetId:"sheet-1", selections:{"sheet-1":{activeCell:{row:79,col:12},ranges:[{start:{row:79,col:12},end:{row:79,col:12}}]}}});
  const scroll = createWorkbookGridViewport({...viewport,width:1,height:1}, () => {}, {"sheet-1":position});
  try {
    scroll.reconcile(scroll.createFrame(session.snapshot())); expect(scroll.capturePositions()).toBeUndefined();
    scroll.syncViewport(viewport); scroll.reconcile(scroll.createFrame(session.snapshot()));
    expect(scroll.snapshot()).toMatchObject(position);
    expect(scroll.capturePositions()).toEqual({"sheet-1":position});
    scroll.reconcile(scroll.createFrame(session.snapshot())); expect(scroll.snapshot()).toMatchObject(position);
    scroll.syncViewport({...viewport,width:350,height:200}); scroll.reconcile(scroll.createFrame(session.snapshot()));
    expect(scroll.snapshot()).toMatchObject({...position,width:350,height:200});
    session.beginEdit("continued"); scroll.reconcile(scroll.createFrame(session.snapshot()));
    expect(scroll.snapshot().scrollTop).toBeGreaterThan(0);
  } finally {session.dispose();}
});

it("captures current plus inactive positions immutably, keys renames by ID and prunes deletions", async () => {
  const session = createWorkbookSession({rows:100,cols:30}, () => {}), scroll = createWorkbookGridViewport(viewport, () => {});
  const frame = () => scroll.reconcile(scroll.createFrame(session.snapshot()));
  try {
    frame(); scroll.wheel({deltaX:200,deltaY:700}); const first = scroll.capturePositions();
    expect(first).toEqual({"sheet-1":{scrollLeft:200,scrollTop:700}});
    await session.createSheet("Second"); frame(); scroll.wheel({deltaX:300,deltaY:900});
    expect(scroll.capturePositions()).toEqual({"sheet-1":{scrollLeft:200,scrollTop:700},"sheet-2":{scrollLeft:300,scrollTop:900}});
    await session.execute({kind:"sheet.rename",sheetId:"sheet-1",name:"New Name"}); frame();
    session.activateSheet("sheet-1"); frame(); expect(scroll.snapshot()).toMatchObject({scrollLeft:200,scrollTop:700});
    await session.execute({kind:"sheet.delete",sheetId:"sheet-2"}); frame();
    expect(scroll.capturePositions()).toEqual({"sheet-1":{scrollLeft:200,scrollTop:700}});
    expect(first).toEqual({"sheet-1":{scrollLeft:200,scrollTop:700}});
  } finally {session.dispose();}
});

it("clamps oversized offsets with frozen/hidden axes, falls back from corrupt offsets and ignores deleted IDs", async () => {
  const session = createWorkbookSession({rows:10,cols:10}, () => {});
  try {
    await session.execute({kind:"sheet.setFreeze",sheetId:"sheet-1",rows:2,cols:2});
    await session.execute({kind:"sheet.setAxisVisibility",sheetId:"sheet-1",axis:"row",writes:[{index:3,hidden:true}]});
    const scroll = createWorkbookGridViewport(viewport, () => {}, {"sheet-1":{scrollLeft:1e9,scrollTop:1e9},deleted:{scrollLeft:50,scrollTop:50}});
    const frame = scroll.createFrame(session.snapshot()); scroll.reconcile(frame);
    expect(scroll.snapshot().scrollLeft).toBe(frame.scrollbarModel.horizontal?.maxScroll ?? 0);
    expect(scroll.snapshot().scrollTop).toBe(frame.scrollbarModel.vertical?.maxScroll ?? 0);
    expect(Object.keys(scroll.capturePositions()!)).toEqual(["sheet-1"]);
    const corrupt = createWorkbookGridViewport(viewport, () => {}, {"sheet-1":{scrollLeft:-1,scrollTop:NaN}});
    corrupt.reconcile(corrupt.createFrame(session.snapshot())); expect(corrupt.snapshot()).toMatchObject({scrollLeft:0,scrollTop:0});
  } finally {session.dispose();}
});

it("restores split pane positions and activation through renderer-owned geometry", () => {
  const session = createWorkbookSession({rows:100,cols:30}, () => {}), options = {splitPane:{preference:{horizontalRatio:0.5,verticalRatio:0.5}}};
  try {
    const scroll = createWorkbookGridViewport({...viewport,height:600}, () => {});
    scroll.reconcile(scroll.createFrame(session.snapshot(),options));
    let frame = scroll.createFrame(session.snapshot(),options);
    const pane = frame.frame.renderTransaction.splitPane!.panes.find(pane => pane.id === "bottom-right")!;
    scroll.activatePane({x:pane.rect.left+10,y:pane.rect.top+10}); scroll.wheel({deltaX:150,deltaY:500});
    scroll.reconcile(scroll.createFrame(session.snapshot(),options));
    const saved = scroll.capturePositions();
    const restored = createWorkbookGridViewport({...viewport,width:1,height:1}, () => {}, saved);
    restored.reconcile(restored.createFrame(session.snapshot(),options));
    restored.syncViewport({...viewport,height:600}); restored.reconcile(restored.createFrame(session.snapshot(),options));
    frame = restored.createFrame(session.snapshot(),options);
    expect(frame.frame.renderTransaction.splitPane!.activePaneId).toBe("bottom-right");
    expect(restored.capturePositions()).toEqual(saved);
    restored.syncViewport({...viewport,width:400,height:400}); restored.reconcile(restored.createFrame(session.snapshot(),options));
    expect(restored.snapshot().scrollTop).toBeGreaterThan(0);
    expect(frame.frame.renderTransaction.splitPane!.panes).toHaveLength(4);
  } finally {session.dispose();}
});

it("defers geometry without losing navigation or sheet ownership while the grid has no cell area", async () => {
  const session = createWorkbookSession({rows:100,cols:30}, () => {});
  const initial = {...viewport,scrollLeft:100,scrollTop:300};
  const scroll = createWorkbookGridViewport(initial, () => {});
  const frame = () => scroll.reconcile(scroll.createFrame(session.snapshot()));
  try {
    frame(); scroll.syncViewport({...initial,width:1,height:1}); frame();
    session.goTo("M80"); frame();
    scroll.syncViewport(initial); frame();
    expect(scroll.snapshot().scrollTop).toBeGreaterThan(1000);
    const first = scroll.capturePositions()!["sheet-1"];
    scroll.syncViewport({...initial,width:1,height:1}); frame();
    await session.createSheet("Second"); frame();
    expect(scroll.capturePositions()).toBeUndefined();
    scroll.syncViewport(initial); frame();
    expect(scroll.snapshot()).toMatchObject({scrollLeft:0,scrollTop:0});
    expect(scroll.capturePositions()).toEqual({"sheet-1":first,"sheet-2":{scrollLeft:0,scrollTop:0}});
    session.activateSheet("sheet-1"); frame();
    expect(scroll.snapshot()).toMatchObject(first);
  } finally {session.dispose();}
});

it("reveals new navigation made before the initial restored grid can be measured", () => {
  const session = createWorkbookSession({rows:100,cols:30}, () => {});
  const scroll = createWorkbookGridViewport({...viewport,width:1,height:1}, () => {}, {"sheet-1":{scrollLeft:0,scrollTop:0}});
  const frame = () => scroll.reconcile(scroll.createFrame(session.snapshot()));
  try {
    frame(); session.goTo("M80"); frame();
    scroll.syncViewport(viewport); frame();
    expect(scroll.snapshot().scrollTop).toBeGreaterThan(1000);
    expect(scroll.snapshot().scrollLeft).toBeGreaterThan(0);
  } finally {session.dispose();}
});

it.each([undefined,{"sheet-2":{scrollLeft:0,scrollTop:0}}])("reveals navigation after an unmeasured sheet transition with seeds %j", async seeds => {
  const session = createWorkbookSession({rows:100,cols:30}, () => {});
  await session.createSheet("Second"); session.activateSheet("sheet-1");
  const initial = {...viewport,scrollLeft:100,scrollTop:300};
  const scroll = createWorkbookGridViewport(initial, () => {}, seeds);
  const frame = () => scroll.reconcile(scroll.createFrame(session.snapshot()));
  try {
    frame(); scroll.syncViewport({...initial,width:1,height:1}); frame();
    session.activateSheet("sheet-2"); frame(); session.goTo("M80"); frame();
    scroll.syncViewport(initial); frame();
    expect(scroll.snapshot().scrollTop).toBeGreaterThan(1000);
    expect(scroll.capturePositions()!["sheet-1"]).toEqual({scrollLeft:100,scrollTop:300});
  } finally {session.dispose();}
});
