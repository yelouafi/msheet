import {expect, it} from "vitest";
import {createBrowserWorkbookFileAccess, fileFingerprint, isLinkableWorkbookFile} from "../workbook-file-access";

/** A browser handle recording what was done to it, in order (the order is the contract: abort after a failed write). */
function browserHandle({failWrite = false, failClose = false, permission = "granted" as PermissionState, requested = undefined as PermissionState | undefined} = {}) {
  const log: string[] = [];
  const file = new File([new Uint8Array([1, 2])], "Plan.msheet", {lastModified: 7});
  const handle = {
    name: "Plan.msheet", log,
    getFile: async () => {log.push("getFile"); return file;},
    queryPermission: async (options: unknown) => {log.push(`query:${JSON.stringify(options)}`); return permission;},
    requestPermission: async (options: unknown) => {log.push(`request:${JSON.stringify(options)}`); return requested ?? permission;},
    createWritable: async (...args: unknown[]) => {
      log.push(`createWritable:${args.length}`);
      return {
        write: async (data: Uint8Array) => {log.push(`write:${[...data]}`); if (failWrite) throw new DOMException("Disk full", "QuotaExceededError");},
        close: async () => {log.push("close"); if (failClose) throw new DOMException("Swap file could not replace the file", "InvalidModificationError");},
        abort: async () => {log.push("abort");},
      };
    },
  };
  return handle;
}
const scope = (picker: (options: unknown) => Promise<unknown[]>) => ({showOpenFilePicker: picker as never, FileSystemFileHandle: {prototype: {createWritable() {}}}});

it("is missing without the open picker or writable file handles", () => {
  expect(createBrowserWorkbookFileAccess({})).toBeUndefined();
  expect(createBrowserWorkbookFileAccess({showOpenFilePicker: async () => [], FileSystemFileHandle: {prototype: {}}} as never)).toBeUndefined();
  expect(createBrowserWorkbookFileAccess(scope(async () => []))).toBeDefined();
});

it("returns the picked file with its handle, and null when the picker is cancelled; other picker errors reject", async () => {
  const handle = browserHandle();
  const picked = await createBrowserWorkbookFileAccess(scope(async () => [handle]))!.pickOpen!();
  expect(picked?.handle).toBe(handle);
  expect([picked?.file.name, picked?.file.size]).toEqual(["Plan.msheet", 2]);
  expect(await createBrowserWorkbookFileAccess(scope(async () => {throw new DOMException("The user aborted a request.", "AbortError");}))!.pickOpen!()).toBeNull();
  await expect(createBrowserWorkbookFileAccess(scope(async () => {throw new DOMException("Blocked", "SecurityError");}))!.pickOpen!())
    .rejects.toMatchObject({name: "SecurityError"});
});

it("queries, then requests read-write permission, both started synchronously in the caller's gesture", async () => {
  const access = createBrowserWorkbookFileAccess(scope(async () => []))!;
  const prompted = browserHandle({permission: "prompt", requested: "granted"});
  const request = access.permission(prompted, true);
  // Both calls have started before the caller's synchronous gesture handler returns.
  expect(prompted.log).toEqual(['query:{"mode":"readwrite"}', 'request:{"mode":"readwrite"}']);
  expect(await request).toBe(true);
  const refused = browserHandle({permission: "prompt", requested: "denied"});
  expect(await access.permission(refused, true)).toBe(false);
  // Already granted: the query answers (requesting again never prompts).
  const granted = browserHandle({permission: "granted", requested: "denied"});
  expect(await access.permission(granted, true)).toBe(true);
  const queried = browserHandle({permission: "prompt"});
  expect(await access.permission(queried, false)).toBe(false);
  expect(queried.log).toEqual(['query:{"mode":"readwrite"}']);
});

it("writes through a fresh swap file and aborts it when the write fails", async () => {
  const access = createBrowserWorkbookFileAccess(scope(async () => []))!;
  const ok = browserHandle();
  await access.write(ok, new Uint8Array([3, 4]));
  // createWritable() without options: never keepExistingData.
  expect(ok.log).toEqual(["createWritable:0", "write:3,4", "close"]);
  const failing = browserHandle({failWrite: true});
  await expect(access.write(failing, new Uint8Array([5]))).rejects.toMatchObject({name: "QuotaExceededError"});
  expect(failing.log).toEqual(["createWritable:0", "write:5", "abort"]);
  const closing = browserHandle({failClose: true});
  await expect(access.write(closing, new Uint8Array([6]))).rejects.toMatchObject({name: "InvalidModificationError"});
  expect(closing.log).toEqual(["createWritable:0", "write:6", "close", "abort"]);
  expect((await access.read(ok)).lastModified).toBe(7);
});

it("fingerprints files and links only native workbooks", () => {
  expect(fileFingerprint({size: 3, lastModified: 9})).toEqual({size: 3, lastModified: 9});
  expect(fileFingerprint({size: -1, lastModified: 9})).toBeNull();
  expect(fileFingerprint({size: 3, lastModified: Number.NaN})).toBeNull();
  expect([isLinkableWorkbookFile("Plan.MSHEET"), isLinkableWorkbookFile("Plan.xlsx"), isLinkableWorkbookFile("Plan.msheet.csv")]).toEqual([true, false, false]);
});
