import {expect, it, vi} from "vitest";
import {IndexedDbWorkbookLibrary} from "../workbook-library";

function fixture() {
  const requests: Record<string, any>[] = [];
  const open = vi.fn(() => {const request = {result: undefined, error: null}; requests.push(request); return request;});
  return {requests, open, repository: new IndexedDbWorkbookLibrary({open} as unknown as IDBFactory)};
}
function database() {
  const transactions: Record<string, any>[] = [];
  let closed = false;
  const db: Record<string, any> = {close: () => {closed = true;}, transaction: () => {
    const read: Record<string, any> = {}, records: unknown[] = [];
    const transaction = {read, records, objectStore: () => ({get: () => read, add: (record: unknown) => records.push(record)})};
    transactions.push(transaction); return transaction;
  }};
  return {db, get closed() {return closed;}, transactions};
}
async function opened(f: ReturnType<typeof fixture>, index: number, db: ReturnType<typeof database>) {
  f.requests[index].result = db.db; f.requests[index].onsuccess();
  await Promise.resolve(); await Promise.resolve();
}
function completeRead(db: ReturnType<typeof database>, index: number, value: unknown) {
  const transaction = db.transactions[index]; transaction.read.result = value; transaction.read.onsuccess(); transaction.oncomplete();
}

it("shares an open attempt, rejects its callers and permits a later retry", async () => {
  const f = fixture(), first = f.repository.active(), second = f.repository.active();
  const failure = Error("temporary open failure"), results = Promise.allSettled([first, second]);
  expect(f.requests).toHaveLength(1);
  f.requests[0].error = failure; f.requests[0].onerror();
  expect(await results).toEqual([{status: "rejected", reason: failure}, {status: "rejected", reason: failure}]);
  const retry = f.repository.active();
  expect(f.requests).toHaveLength(2);
  const db = database(); await opened(f, 1, db);
  expect(db.transactions).toHaveLength(1);
  completeRead(db, 0, "retained-record"); expect(await retry).toBe("retained-record");
});

it("reopens after version changes and ignores close events from the old connection", async () => {
  const f = fixture(), initial = f.repository.active(), old = database();
  await opened(f, 0, old); completeRead(old, 0, undefined); expect(await initial).toBeNull();
  old.db.onversionchange(); expect(old.closed).toBe(true);
  const save = f.repository.create(new Uint8Array([7])), current = database();
  expect(f.requests).toHaveLength(2); await opened(f, 1, current);
  expect(current.transactions).toHaveLength(1);
  expect(current.transactions[0].records).toHaveLength(2);
  expect(current.transactions[0].records[1]).toEqual(new Uint8Array([7]));
  current.transactions[0].oncomplete(); const saved = await save;
  expect(saved.document).toEqual(new Uint8Array([7]));
  old.db.onclose();
  const read = f.repository.active(); await Promise.resolve(); await Promise.resolve();
  expect(f.requests).toHaveLength(2); expect(current.transactions).toHaveLength(2);
  completeRead(current, 1, saved.entry.id); expect(await read).toBe(saved.entry.id);
});

it("reopens unexpectedly closed connections without treating aborted writes as saved", async () => {
  const f = fixture(), save = f.repository.create(new Uint8Array([1])), old = database();
  await opened(f, 0, old);
  const result = Promise.allSettled([save]), failure = Error("transaction aborted");
  old.transactions[0].error = failure; old.transactions[0].onabort(); old.db.onclose();
  expect(await result).toEqual([{status: "rejected", reason: failure}]);
  const retry = f.repository.create(new Uint8Array([9])), current = database();
  expect(f.requests).toHaveLength(2); await opened(f, 1, current);
  let settled = false; void retry.then(() => {settled = true;});
  await Promise.resolve(); expect(settled).toBe(false);
  expect(current.transactions).toHaveLength(1); expect(current.transactions[0].records).toHaveLength(2);
  current.transactions[0].oncomplete();
  expect((await retry).document).toEqual(new Uint8Array([9]));
});

it("allows retry when opening the database throws synchronously", async () => {
  const f = fixture(), failure = Error("open blocked");
  f.open.mockImplementationOnce(() => {throw failure;});
  await expect(f.repository.active()).rejects.toBe(failure);
  const retry = f.repository.active(), current = database();
  expect(f.requests).toHaveLength(1); await opened(f, 0, current);
  completeRead(current, 0, "saved"); expect(await retry).toBe("saved");
});
