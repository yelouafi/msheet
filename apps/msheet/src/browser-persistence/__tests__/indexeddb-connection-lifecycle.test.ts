import {expect, it, vi} from "vitest";
import {IndexedDbPersistenceBackend} from "../backend";

function fixture() {
  const requests: Record<string, any>[] = [];
  const open = vi.fn(() => {const request = {result: undefined, error: null}; requests.push(request); return request;});
  return {requests, open, backend: new IndexedDbPersistenceBackend({open} as unknown as IDBFactory, "current")};
}
function database() {
  const transactions: Record<string, any>[] = [];
  const close = vi.fn();
  const db: Record<string, any> = {close, objectStoreNames: {contains: () => true}, transaction: vi.fn(() => {
    const read: Record<string, any> = {}, put = vi.fn();
    const transaction = {read, put, objectStore: () => ({get: () => read, put})};
    transactions.push(transaction); return transaction;
  })};
  return {db, close, transactions};
}
async function opened(f: ReturnType<typeof fixture>, index: number, db: ReturnType<typeof database>) {
  f.requests[index].result = db.db; f.requests[index].onsuccess();
  await Promise.resolve(); await Promise.resolve();
}
function completeRead(db: ReturnType<typeof database>, index: number, value: unknown) {
  const request = db.transactions[index].read; request.result = value; request.onsuccess();
}

it("shares an open attempt, rejects its callers and permits a later retry", async () => {
  const f = fixture(), first = f.backend.load(), second = f.backend.load();
  expect(f.open).toHaveBeenCalledOnce();
  const failure = Error("temporary open failure");
  const results = Promise.allSettled([first, second]);
  f.requests[0].error = failure; f.requests[0].onerror();
  expect(await results).toEqual([{status: "rejected", reason: failure}, {status: "rejected", reason: failure}]);
  const retry = f.backend.load(); expect(f.open).toHaveBeenCalledTimes(2);
  const db = database(); await opened(f, 1, db); completeRead(db, 0, new TextEncoder().encode("retained record"));
  expect(await retry).toEqual(new TextEncoder().encode("retained record"));
});

it("reopens after version changes and ignores close events from the old connection", async () => {
  const f = fixture(), initial = f.backend.load(), old = database();
  await opened(f, 0, old); completeRead(old, 0, undefined); expect(await initial).toBeNull();
  old.db.onversionchange(); expect(old.close).toHaveBeenCalledOnce();
  const save = f.backend.save(new TextEncoder().encode("latest")), current = database();
  expect(f.open).toHaveBeenCalledTimes(2); await opened(f, 1, current);
  expect(current.transactions[0].put).toHaveBeenCalledWith(new TextEncoder().encode("latest"), "current");
  current.transactions[0].oncomplete(); await save;
  old.db.onclose();
  const read = f.backend.load(); await Promise.resolve(); await Promise.resolve();
  expect(f.open).toHaveBeenCalledTimes(2); completeRead(current, 1, new TextEncoder().encode("latest"));
  expect(await read).toEqual(new TextEncoder().encode("latest"));
});

it("reopens unexpectedly closed connections without treating aborted writes as saved", async () => {
  const f = fixture(), save = f.backend.save(new TextEncoder().encode("first")), old = database();
  await opened(f, 0, old);
  const result = Promise.allSettled([save]);
  const failure = Error("transaction aborted");
  old.transactions[0].error = failure; old.transactions[0].onabort(); old.db.onclose();
  expect(await result).toEqual([{status: "rejected", reason: failure}]);
  const retry = f.backend.save(new TextEncoder().encode("latest")), current = database();
  expect(f.open).toHaveBeenCalledTimes(2); await opened(f, 1, current);
  let settled = false; void retry.then(() => {settled = true;});
  await Promise.resolve(); expect(settled).toBe(false);
  current.transactions[0].oncomplete(); await retry;
  expect(current.transactions[0].put).toHaveBeenCalledWith(new TextEncoder().encode("latest"), "current");
});

it("allows retry when opening the database throws synchronously", async () => {
  const f = fixture(), failure = Error("open blocked");
  f.open.mockImplementationOnce(() => {throw failure;});
  await expect(f.backend.load()).rejects.toBe(failure);
  const retry = f.backend.load(), current = database();
  expect(f.open).toHaveBeenCalledTimes(2); await opened(f, 0, current);
  completeRead(current, 0, new TextEncoder().encode("saved")); expect(await retry).toEqual(new TextEncoder().encode("saved"));
});
