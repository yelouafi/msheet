// @vitest-environment jsdom
import {afterEach, expect, it, vi} from "vitest";
import {scheduleWorkspaceSurfacePreload, workspaceSurfaces} from "../workspace-surfaces";

afterEach(() => {vi.useRealTimers(); vi.unstubAllGlobals();});

it("registers every barrel export under its own name", async () => {
  const barrel = await import("../workspace-lazy-surfaces");
  const names = Object.keys(barrel).sort();
  expect(names).toHaveLength(20);
  expect(names).toContain("WorkbookReopenDialog");
  expect(names).toContain("WorkbookFileChangedDialog");
  expect(names).toContain("WorkbookSaveAsDialog");
  expect(names).toContain("WorkbookVersionHistoryDialog");
  expect(Object.keys(workspaceSurfaces).sort()).toEqual(names);
  for (const name of names) expect(workspaceSurfaces[name as keyof typeof workspaceSurfaces].name).toBe(name);
});

it("preloads a second after mount without requestIdleCallback, silently on failure, and not after cancel", async () => {
  vi.useFakeTimers();
  vi.stubGlobal("requestIdleCallback", undefined);
  let calls = 0;
  const failing = () => {calls++; return Promise.reject(new TypeError("Importing a module script failed."));};
  scheduleWorkspaceSurfacePreload(failing);
  vi.advanceTimersByTime(999);
  expect(calls).toBe(0);
  vi.advanceTimersByTime(1);
  expect(calls).toBe(1);
  await vi.runAllTimersAsync();
  const cancel = scheduleWorkspaceSurfacePreload(failing);
  cancel();
  vi.advanceTimersByTime(2_000);
  expect(calls).toBe(1);
});

it("preloads when the browser is idle where requestIdleCallback exists", () => {
  const idle: (() => void)[] = [];
  vi.stubGlobal("requestIdleCallback", (callback: () => void, options: {timeout: number}) => {idle.push(callback); expect(options.timeout).toBe(5_000); return idle.length;});
  vi.stubGlobal("cancelIdleCallback", (id: number) => {idle.splice(id - 1, 1);});
  let calls = 0;
  scheduleWorkspaceSurfacePreload(() => {calls++; return Promise.resolve();});
  expect(calls).toBe(0);
  expect(idle).toHaveLength(1);
  idle[0]();
  expect(calls).toBe(1);
});
