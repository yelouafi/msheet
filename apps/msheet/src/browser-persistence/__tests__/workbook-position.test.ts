import {afterEach, expect, it, vi} from "vitest";
import {IDBFactory} from "fake-indexeddb";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookPosition, readWorkbookPosition, workbookPositionKey} from "../workbook-position";
import {IndexedDbWorkbookLibrary} from "../workbook-library";
import {openWorkbookLibraryHost} from "../workbook-library-host";

function storage() {
  const entries = new Map<string,string>();
  return {entries, getItem:(id:string)=>entries.get(id)??null, removeItem:(id:string)=>{entries.delete(id);}, setItem:vi.fn((id:string,value:string)=>{entries.set(id,value);})};
}
afterEach(() => {vi.useRealTimers(); vi.restoreAllMocks();});

it("coalesces continuous navigation in fixed windows and persists only local navigation/viewport fields", () => {
  vi.useFakeTimers();
  const store = storage(), session = createWorkbookSession({rows:100,cols:30}, () => {}), binding = createWorkbookPosition("A",session,undefined,store);
  binding.activate(); const original = session.snapshot();
  let positions = {"sheet-1":{scrollLeft:300,scrollTop:700}};
  binding.attachViewport(()=>positions);
  try {
    for (let i=0;i<5;i++) {session.navigate("down"); binding.viewportChanged(); vi.advanceTimersByTime(100);}
    expect(store.setItem).toHaveBeenCalledTimes(1);
    expect(readWorkbookPosition("A",store)?.navigation).toEqual({activeSheetId:"sheet-1",selections:{"sheet-1":{activeCell:{row:5,col:0},ranges:[{start:{row:5,col:0},end:{row:5,col:0}}]}}});
    positions = {"sheet-1":{scrollLeft:350,scrollTop:800}};
    binding.viewportChanged(); session.beginEdit("unfinished secret"); binding.flush();
    const record = JSON.parse(store.getItem(workbookPositionKey("A"))!);
    expect(Object.keys(record).sort()).toEqual(["navigation","positions","version"]);
    expect(record.positions).toEqual(positions);
    expect(store.getItem(workbookPositionKey("A"))).not.toContain("unfinished secret");
    expect(session.snapshot().workbook).toBe(original.workbook);
    expect(session.snapshot().history).toEqual(original.history);
  } finally {binding.dispose();session.dispose();}
});

it("flushes the old identity before disposal and ignores its late timers/renderer callbacks", () => {
  vi.useFakeTimers();
  const store = storage(), first = createWorkbookSession({rows:100,cols:30},()=>{}), second = createWorkbookSession({},()=>{});
  const a = createWorkbookPosition("A",first,undefined,store), b = createWorkbookPosition("B",second,undefined,store);
  a.activate(); const detach = a.attachViewport(()=>({"sheet-1":{scrollLeft:100,scrollTop:500}}));
  first.navigate("down"); a.viewportChanged(); a.dispose(); first.dispose();
  const savedA = store.getItem(workbookPositionKey("A"));
  b.activate(); b.attachViewport(()=>({"sheet-1":{scrollLeft:0,scrollTop:0}})); second.navigate("right");
  a.viewportChanged(); a.attachViewport(()=>({"sheet-1":{scrollLeft:999,scrollTop:999}})); detach();
  vi.advanceTimersByTime(1000);
  expect(store.getItem(workbookPositionKey("A"))).toBe(savedA);
  expect(readWorkbookPosition("B",store)?.positions).toEqual({"sheet-1":{scrollLeft:0,scrollTop:0}});
  expect(store.setItem.mock.calls.map(call=>call[0])).toEqual([workbookPositionKey("A"),workbookPositionKey("B")]);
  b.dispose();second.dispose();
});

it("preserves a prepared but inactive entry and tolerates storage failure", () => {
  const store = storage(), session = createWorkbookSession({},()=>{});
  store.setItem(workbookPositionKey("A"),JSON.stringify({version:1,navigation:{activeSheetId:"saved"},positions:{keep:true}}));
  const before = store.getItem(workbookPositionKey("A")), binding = createWorkbookPosition("A",session,readWorkbookPosition("A",store),store);
  binding.flush(); binding.dispose(); expect(store.getItem(workbookPositionKey("A"))).toBe(before);
  const broken = {getItem:()=>{throw Error("unavailable");},setItem:()=>{throw Error("quota");},removeItem:()=>{}};
  expect(readWorkbookPosition("A",broken)).toBeUndefined();
  const active = createWorkbookPosition("A",session,undefined,broken); active.activate(); session.navigate("right");
  expect(()=>active.flush()).not.toThrow(); expect(session.snapshot().selection.activeCell.col).toBe(1);
  active.dispose();session.dispose();
});

it.each(["{bad", "null", "[]", '{"version":99}', ' '.repeat(262145)])("ignores malformed or excessive saved state", text => {
  const store = storage(); store.setItem(workbookPositionKey("A"),text);
  expect(readWorkbookPosition("A",store)).toBeUndefined();
});

it("restores through library switches/startup without content saves, and keeps new IDs independent", async () => {
  const store = storage(), repository = new IndexedDbWorkbookLibrary(new IDBFactory());
  const options = {runtime:{rows:100,cols:30},onError:()=>{},positionStorage:store};
  const host = await openWorkbookLibraryHost(repository,options);
  try {
    const first = host.entry.id;
    expect((await host.session.createSheet("Sheet2")).status).toBe("committed"); await host.flush();
    const stored = await repository.get(first), before = host.session.snapshot(), save = vi.spyOn(repository,"save");
    host.session.goTo("M80:N81"); host.position.attachViewport(()=>({"sheet-2":{scrollLeft:700,scrollTop:1600}}));
    host.position.viewportChanged(); host.flushPosition();
    expect(host.session.snapshot().workbook).toBe(before.workbook); expect(host.session.snapshot().history).toEqual(before.history);
    expect(await repository.get(first)).toEqual(stored); expect(save).not.toHaveBeenCalled();
    await host.create(); const second = host.entry.id;
    expect(second).not.toBe(first); expect(host.session.snapshot().selection.activeCell).toEqual({row:0,col:0});
    expect(host.position.initialPositions).toBeUndefined(); host.session.goTo("C4");
    await host.open(first);
    expect(host.session.snapshot()).toMatchObject({activeSheetId:"sheet-2",selection:{activeCell:{row:79,col:12}}});
    expect(host.position.initialPositions).toEqual({"sheet-2":{scrollLeft:700,scrollTop:1600}});
    expect(host.session.snapshot().history.undoDepth).toBe(0); // Existing reopen policy.
    const next = await openWorkbookLibraryHost(repository,options);
    try {expect(next.entry.id).toBe(first);expect(next.session.snapshot().selection.activeCell).toEqual({row:79,col:12});}
    finally {next.dispose();await next.flush();}
    expect(await repository.get(first)).toEqual(stored); expect(save).not.toHaveBeenCalled();
    const savedView = store.getItem(workbookPositionKey(first)); await host.open(second);
    await host.rename(first,"Renamed while inactive"); expect(store.getItem(workbookPositionKey(first))).toBe(savedView);
    await host.open(first); expect(host.session.snapshot().activeSheetId).toBe("sheet-2");
    await host.remove(second); expect(store.getItem(workbookPositionKey(second))).toBeNull();
  } finally {host.dispose();await host.flush();}
});
