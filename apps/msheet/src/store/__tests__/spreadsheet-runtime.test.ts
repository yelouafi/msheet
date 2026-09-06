import { beforeEach, describe, expect, it, vi } from "vitest";
import {
  getSpreadsheetRuntime,
  resetSpreadsheetRuntime,
  runWithCurrentSpreadsheetKeyboardNavigation,
  subscribeCurrentSpreadsheetRuntimeInvalidation,
} from "../spreadsheet-runtime";

describe("spreadsheet runtime invalidation scopes", () => {
  it("owns workbook and session subscriber logging at the app boundary", () => {
    const log = vi.spyOn(console, "error").mockImplementation(() => {});
    const runtime = getSpreadsheetRuntime();
    const workbookFailure = new Error("workbook subscriber"), sessionFailure = new Error("session subscriber");
    const unsubscribeWorkbook = runtime.engine.subscribe(() => {throw workbookFailure;});
    const unsubscribeSession = runtime.session.subscribe(() => {throw sessionFailure;});
    try {
      const sheetId = runtime.session.getState().activeSheetId;
      expect(runtime.engine.setCellInput(sheetId, 0, 0, "value")).toEqual({ok: true});
      runtime.session.selection.setActiveCell({row: 1, col: 1});
      expect(log).toHaveBeenCalledWith("Workbook subscriber failed.", workbookFailure);
      expect(log).toHaveBeenCalledWith("Spreadsheet session subscriber failed.", sessionFailure);
    } finally {unsubscribeWorkbook(); unsubscribeSession(); log.mockRestore();}
  });
  beforeEach(() => {
    resetSpreadsheetRuntime({
      persistence: null,
      rows: 20,
      cols: 10,
      formulaFunctionPacks: [],
    });
  });

  it("keeps interaction-only changes out of renderer invalidation", () => {
    const runtime = getSpreadsheetRuntime();
    const broadListener = vi.fn();
    const rendererListener = vi.fn();
    const unsubscribeBroad = runtime.subscribeInvalidation(broadListener);
    const unsubscribeRenderer = runtime.subscribeRendererInvalidation(rendererListener);

    runtime.interaction.focusEditor();

    expect(broadListener).toHaveBeenCalledTimes(1);
    expect(rendererListener).not.toHaveBeenCalled();

    runtime.session.selection.setActiveCell({ row: 1, col: 1 });
    expect(rendererListener).toHaveBeenCalledTimes(1);

    rendererListener.mockClear();
    runtime.engine.setCellInput(
      runtime.session.getState().activeSheetId,
      0,
      0,
      "changed",
    );
    expect(rendererListener).toHaveBeenCalledTimes(1);

    unsubscribeBroad();
    unsubscribeRenderer();
  });

  it("frame-throttles broad app invalidation during rapid session changes", () => {
    vi.useFakeTimers();
    const listener = vi.fn();
    const unsubscribe = subscribeCurrentSpreadsheetRuntimeInvalidation(listener);
    const runtime = getSpreadsheetRuntime();

    runtime.session.selection.setActiveCell({ row: 1, col: 0 });
    runtime.session.selection.setActiveCell({ row: 2, col: 0 });
    runtime.session.selection.setActiveCell({ row: 3, col: 0 });
    expect(listener).toHaveBeenCalledTimes(2);
    runtime.session.selection.setActiveCell({ row: 4, col: 0 });
    vi.advanceTimersByTime(15);
    expect(listener).toHaveBeenCalledTimes(2);
    vi.advanceTimersByTime(1);
    expect(listener).toHaveBeenCalledTimes(3);

    unsubscribe();
    vi.useRealTimers();
  });

  it("publishes non-selection session changes immediately", () => {
    vi.useFakeTimers();
    const listener = vi.fn();
    const unsubscribe = subscribeCurrentSpreadsheetRuntimeInvalidation(listener);

    getSpreadsheetRuntime().session.printing.setScope("selection");

    expect(listener).toHaveBeenCalledTimes(1);
    unsubscribe();
    vi.useRealTimers();
  });

  it("frame-throttles keyboard navigation from the first selection change", () => {
    vi.useFakeTimers();
    const listener = vi.fn();
    const unsubscribe = subscribeCurrentSpreadsheetRuntimeInvalidation(listener);

    runWithCurrentSpreadsheetKeyboardNavigation(() => {
      getSpreadsheetRuntime().session.selection.navigate("down");
    });

    expect(listener).not.toHaveBeenCalled();
    vi.advanceTimersByTime(16);
    expect(listener).toHaveBeenCalledTimes(1);
    unsubscribe();
    vi.useRealTimers();
  });

  it("lets the browser paint between large text-paste staging chunks", async () => {
    const frameCallbacks: FrameRequestCallback[] = [];
    vi.stubGlobal("requestAnimationFrame", (callback: FrameRequestCallback) => {
      frameCallbacks.push(callback);
      return frameCallbacks.length;
    });
    try {
      const runtime = getSpreadsheetRuntime();
      const sheetId = runtime.session.getState().activeSheetId;
      const pendingPaste = runtime.session.clipboard.pasteTextAsync(
        Array.from({ length: 15_001 }, () => "Repeated value").join("\n"),
      );

      await Promise.resolve();
      await Promise.resolve();
      expect(frameCallbacks).toHaveLength(1);
      expect(runtime.engine.getState().sheets[sheetId]!.cells).toEqual({});

      frameCallbacks[0]!(performance.now());
      await pendingPaste;

      expect(Object.keys(runtime.engine.getState().sheets[sheetId]!.cells))
        .toHaveLength(15_001);
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it("falls back to synchronous executors when workers are blocked", async () => {
    vi.stubGlobal("Worker", class BlockedWorker {
      constructor() {
        throw new Error("blocked by browser policy");
      }
    });
    try {
      expect(() => resetSpreadsheetRuntime({
        persistence: null,
        rows: 20,
        cols: 10,
        formulaFunctionPacks: [],
      })).not.toThrow();

      const runtime = getSpreadsheetRuntime();
      await expect(runtime.session.clipboard.pasteTextAsync("fallback"))
        .resolves.toEqual({ ok: true });
      expect(runtime.engine.getCellData(
        runtime.session.getState().activeSheetId,
        0,
        0,
      )?.input).toBe("fallback");
    } finally {
      vi.unstubAllGlobals();
    }
  });
});
