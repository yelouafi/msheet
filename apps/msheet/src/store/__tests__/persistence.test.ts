import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { PersistedState } from "@msheet/workbook";
import { scheduleDebouncedSave } from "../persistence";

describe("spreadsheet persistence scheduling", () => {
  const setItem = vi.fn();

  beforeEach(() => {
    vi.useFakeTimers();
    setItem.mockReset();
    vi.stubGlobal("localStorage", {
      getItem: vi.fn(() => null),
      removeItem: vi.fn(),
      setItem,
    });
  });

  afterEach(() => {
    vi.clearAllTimers();
    vi.useRealTimers();
    vi.unstubAllGlobals();
  });

  it("coalesces saves before creating the persisted snapshot", () => {
    const firstState = vi.fn((): PersistedState => ({
      sheets: {},
      sheetOrder: ["first"],
    }));
    const latestState = vi.fn((): PersistedState => ({
      sheets: {},
      sheetOrder: ["latest"],
    }));

    scheduleDebouncedSave(firstState);
    scheduleDebouncedSave(latestState);

    expect(firstState).not.toHaveBeenCalled();
    expect(latestState).not.toHaveBeenCalled();
    expect(setItem).not.toHaveBeenCalled();

    vi.advanceTimersByTime(500);

    expect(firstState).not.toHaveBeenCalled();
    expect(latestState).toHaveBeenCalledTimes(1);
    expect(setItem).toHaveBeenCalledWith(
      "msheet-data",
      JSON.stringify({ sheets: {}, sheetOrder: ["latest"] }),
    );
  });
});
