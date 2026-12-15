import {afterEach, expect, it, vi} from "vitest";
import type {WorkbookPersistenceState} from "../browser-persistence/workbook-session-persistence";
import {createWorkbookSave, requestBrowserPersistentStorage} from "../workbook-save";

afterEach(() => {vi.unstubAllGlobals();});

/** A host whose flush settles autosave into `afterFlush` (a retry restarts a failed save first). */
function fakeHost(state: WorkbookPersistenceState, {afterFlush = "saved" as WorkbookPersistenceState, pending = 0, retryOutcome = "saved" as WorkbookPersistenceState} = {}) {
  const host = {
    state, pending, retried: false, calls: [] as string[], duringFlush: undefined as (() => void) | undefined,
    session: {snapshot: () => ({pendingCommandCount: host.pending})},
    retry() {host.calls.push(`retry:${host.state}`); if (host.state !== "error") return; host.retried = true; host.state = "saving";},
    async flush() {
      host.calls.push("flush");
      await Promise.resolve();
      host.duringFlush?.();
      if (host.state === "saving") host.state = host.retried ? retryOutcome : afterFlush;
    },
  };
  return host;
}

it("reports saved only when the flushed autosave is saved and no command is still running", async () => {
  expect(await createWorkbookSave(fakeHost("saving"), () => undefined).save()).toBe(true);
  expect(await createWorkbookSave(fakeHost("saved"), () => undefined).save()).toBe(true);
  expect(await createWorkbookSave(fakeHost("saving", {pending: 1}), () => undefined).save()).toBe(false);
  expect(await createWorkbookSave(fakeHost("saving", {afterFlush: "error"}), () => undefined).save()).toBe(false);
  // A flush that leaves the write in progress (a later write queued behind it) is not a confirmed save.
  expect(await createWorkbookSave(fakeHost("saving", {afterFlush: "saving"}), () => undefined).save()).toBe(false);
});

it("retries a failed autosave before flushing", async () => {
  const recovered = fakeHost("error");
  expect(await createWorkbookSave(recovered, () => undefined).save()).toBe(true);
  expect(recovered.state).toBe("saved");
  const stillFailing = fakeHost("error", {retryOutcome: "error"});
  expect(await createWorkbookSave(stillFailing, () => undefined).save()).toBe(false);
  expect([stillFailing.retried, stillFailing.state]).toEqual([true, "error"]);
  // Without a failure there is nothing to retry; a failure is retried once, before the flush.
  const clean = fakeHost("saved");
  await createWorkbookSave(clean, () => undefined).save();
  expect(clean.calls).toEqual(["flush"]);
  expect(recovered.calls).toEqual(["retry:error", "flush"]);
});

it("reads the pending command count after the flush, not before", async () => {
  const started = fakeHost("saving");
  started.duringFlush = () => {started.pending = 1;};
  expect(await createWorkbookSave(started, () => undefined).save()).toBe(false);
  const finished = fakeHost("saving", {pending: 1});
  finished.duringFlush = () => {finished.pending = 0;};
  expect(await createWorkbookSave(finished, () => undefined).save()).toBe(true);
});

it("requests persistent storage once per page load across Saves and file opens; refusals and rejections are silent", async () => {
  const requests: string[] = [];
  const saver = createWorkbookSave(fakeHost("saved"), () => {requests.push("persist"); return Promise.resolve(false);});
  expect(await saver.save()).toBe(true);
  saver.requestPersistence();
  expect(await saver.save()).toBe(true);
  expect(requests).toEqual(["persist"]);
  const rejected = createWorkbookSave(fakeHost("saved"), () => Promise.reject(new Error("denied")));
  expect(await rejected.save()).toBe(true);
  const throwing = createWorkbookSave(fakeHost("saved"), () => {throw new Error("no storage manager");});
  expect(await throwing.save()).toBe(true);
});

it("asks the browser's Storage API when present and does nothing without it", async () => {
  const persist = vi.fn(async () => true);
  vi.stubGlobal("navigator", {storage: {persist}});
  expect(await requestBrowserPersistentStorage()).toBe(true);
  vi.stubGlobal("navigator", {});
  expect(requestBrowserPersistentStorage()).toBeUndefined();
  expect(await createWorkbookSave(fakeHost("saved")).save()).toBe(true);
  vi.stubGlobal("navigator", {storage: {}});
  expect(await createWorkbookSave(fakeHost("saved")).save()).toBe(true);
});

/** A host with a linked file: what the permission requests and file saves saw. */
function linkedHost({upToDate = false, editing = null as unknown, pending = 0} = {}) {
  const host = {...fakeHost("saved", {pending}), requests: 0, fileLink: {name: "Plan.msheet", upToDate},
    session: {snapshot: () => ({pendingCommandCount: pending, editing})},
    requestFilePermission: async () => {host.requests++; return true;},
    saveToFile: async (confirm: () => Promise<"overwrite" | "saveAs" | "cancel">) => ({status: await confirm() === "overwrite" ? "saved" as const : "cancelled" as const})};
  return host;
}

it("starts the linked file's permission request unless the file already holds everything", () => {
  const stale = linkedHost();
  createWorkbookSave(stale, () => undefined).startFilePermission();
  expect(stale.requests).toBe(1);
  const current = linkedHost({upToDate: true});
  createWorkbookSave(current, () => undefined).startFilePermission();
  expect(current.requests).toBe(0);
  // Something Save commits first makes the file stale after all.
  createWorkbookSave(current, () => undefined).startFilePermission(true);
  expect(current.requests).toBe(1);
  const editing = linkedHost({upToDate: true, editing: {}});
  createWorkbookSave(editing, () => undefined).startFilePermission();
  expect(editing.requests).toBe(1);
  const running = linkedHost({upToDate: true, pending: 1});
  createWorkbookSave(running, () => undefined).startFilePermission();
  expect(running.requests).toBe(1);
  const unlinked = fakeHost("saved");
  expect(() => createWorkbookSave(unlinked, () => undefined).startFilePermission(true)).not.toThrow();
});

it("saves a linked workbook to its file and reports the file's outcome by name", async () => {
  const host = linkedHost();
  expect(await createWorkbookSave(host, () => undefined).save(async () => "overwrite")).toEqual({status: "saved", fileName: "Plan.msheet"});
  expect(await createWorkbookSave(host, () => undefined).save()).toEqual({status: "cancelled", fileName: "Plan.msheet"});
  expect(host.calls).toEqual([]);
});
