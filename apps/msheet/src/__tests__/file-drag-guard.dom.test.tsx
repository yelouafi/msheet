// @vitest-environment jsdom
// Mounting the workspace cancels file drags before its first wait, so the storage and library failure screens and the
// time the library takes to open never let the browser navigate to or download a dropped file.
import {afterEach, expect, it, vi} from "vitest";
import type {Root} from "react-dom/client";
import {mountWorkbookWorkspace} from "../mount-workbook-workspace";
import {CANCELLED_FILE_DRAG, UNTOUCHED_DRAG, dragSequence} from "./drag-test-events";

let disposers: Array<() => void> = [];
afterEach(() => {for (const dispose of disposers) dispose(); disposers = []; vi.unstubAllGlobals(); vi.restoreAllMocks(); localStorage.clear();});
const fakeRoot = () => ({render: vi.fn(), unmount: vi.fn()}) as unknown as Root & {render: ReturnType<typeof vi.fn>};

it("cancels file drags on the storage-unavailable screen, and stops once that screen is disposed", async () => {
  vi.stubGlobal("indexedDB", undefined);
  const root = fakeRoot(), dispose = await mountWorkbookWorkspace(root);
  expect(root.render).toHaveBeenCalledOnce();
  expect([dragSequence(document.body, ["Files"]), dragSequence(document.body, ["text/plain"])]).toEqual([CANCELLED_FILE_DRAG, UNTOUCHED_DRAG]);
  dispose();
  expect(dragSequence(document.body, ["Files"])).toEqual(UNTOUCHED_DRAG);
});

it("cancels file drags on the library-unavailable screen", async () => {
  vi.spyOn(console, "error").mockImplementation(() => {});
  vi.stubGlobal("Worker", undefined);
  vi.stubGlobal("indexedDB", {open: () => {throw Error("blocked");}});
  const root = fakeRoot();
  disposers.push(await mountWorkbookWorkspace(root));
  expect(root.render).toHaveBeenCalledOnce();
  expect([dragSequence(document.body, ["Files"]), dragSequence(document.body, ["text/plain"])]).toEqual([CANCELLED_FILE_DRAG, UNTOUCHED_DRAG]);
});

// Last: the mount never finishes, so its listeners stay for the rest of this file.
it("cancels file drags while the browser library is still opening", async () => {
  vi.stubGlobal("Worker", undefined);
  // An open request that never answers: the host waits for the library.
  vi.stubGlobal("indexedDB", {open: () => ({})});
  const root = fakeRoot();
  void mountWorkbookWorkspace(root);
  await new Promise(resolve => setTimeout(resolve, 20));
  expect(root.render).not.toHaveBeenCalled();
  expect([dragSequence(document.body, ["Files"]), dragSequence(document.body, ["text/plain"])]).toEqual([CANCELLED_FILE_DRAG, UNTOUCHED_DRAG]);
});
