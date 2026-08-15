import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { PersistedState } from "@msheet/workbook";
import type { BrowserPersistenceBackend } from "../../browser-persistence/backend";
import {
  PersistenceCoordinator,
  resetPersistenceCoordinatorForTests,
  scheduleDebouncedSave,
  waitForPersistenceIdle,
} from "../persistence";
import { serializePersistedState } from "../../browser-persistence/serialization";

function createState(label: string): PersistedState {
  return {
    sheets: {
      sheet1: {
        id: "sheet1",
        name: label,
        cells: {
          "0:0": { input: label, value: label },
          "1:0": {
            input: "42",
            value: { kind: "number", value: 42 },
            format: { bgColor: "#ff0000" },
          },
        },
        borderEdges: {},
        merges: {},
        columnWidths: {},
        rowHeights: {},
      },
    },
    sheetOrder: ["sheet1"],
    config: { rows: 100, cols: 26 },
    namedRanges: {},
    tables: {},
    pivotSources: {},
    pivotTables: {},
    sheetObjects: {},
    customColors: ["#ff0000"],
  };
}

describe("persisted-state serialization", () => {
  it("round-trips the persistence model while yielding between cell chunks", async () => {
    const yieldToHost = vi.fn(async () => {});
    const state = createState("large");

    const serialized = await serializePersistedState(state, {
      entriesPerChunk: 1,
      yieldToHost,
    });

    expect(JSON.parse(serialized)).toEqual(JSON.parse(JSON.stringify(state)));
    expect(yieldToHost).toHaveBeenCalled();
  });
});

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
    resetPersistenceCoordinatorForTests();
    vi.clearAllTimers();
    vi.useRealTimers();
    vi.unstubAllGlobals();
  });

  it("coalesces saves before creating the persisted snapshot", async () => {
    const firstState = vi.fn(() => createState("first"));
    const latestState = vi.fn(() => createState("latest"));

    scheduleDebouncedSave(firstState);
    scheduleDebouncedSave(latestState);

    expect(firstState).not.toHaveBeenCalled();
    expect(latestState).not.toHaveBeenCalled();
    expect(setItem).not.toHaveBeenCalled();

    await vi.advanceTimersByTimeAsync(500);
    await waitForPersistenceIdle();

    expect(firstState).not.toHaveBeenCalled();
    expect(latestState).toHaveBeenCalledTimes(1);
    expect(setItem).toHaveBeenCalledTimes(1);
    expect(JSON.parse(setItem.mock.calls[0]?.[1] as string).sheets.sheet1.name)
      .toBe("latest");
  });
});

describe("PersistenceCoordinator", () => {
  it("prefers the IndexedDB record over a legacy localStorage recovery copy", async () => {
    const primary = createState("primary");
    const backend: BrowserPersistenceBackend = {
      load: vi.fn(async () => JSON.stringify(primary)),
      save: vi.fn(async () => {}),
    };
    const legacyStorage = {
      getItem: vi.fn(() => JSON.stringify(createState("legacy"))),
    };
    const coordinator = new PersistenceCoordinator({ backend, legacyStorage });

    await expect(coordinator.load()).resolves.toEqual(primary);
    expect(legacyStorage.getItem)
      .toHaveBeenCalledWith("msheet-data-recovery-authoritative");
    expect(legacyStorage.getItem).not.toHaveBeenCalledWith("msheet-data");
    expect(backend.save).not.toHaveBeenCalled();
  });

  it("loads and non-destructively migrates the legacy recovery copy", async () => {
    const legacy = createState("legacy");
    const legacyRaw = JSON.stringify(legacy);
    const backend: BrowserPersistenceBackend = {
      load: vi.fn(async () => null),
      save: vi.fn(async () => {}),
    };
    const legacyStorage = { getItem: vi.fn(() => legacyRaw) };
    const coordinator = new PersistenceCoordinator({ backend, legacyStorage });

    await expect(coordinator.load()).resolves.toEqual(legacy);
    expect(backend.save).toHaveBeenCalledWith(legacyRaw);
    expect(legacyStorage.getItem)
      .toHaveBeenCalledWith("msheet-data-recovery-authoritative");
    expect(legacyStorage.getItem).toHaveBeenCalledWith("msheet-data");
  });

  it("serializes writes in revision order and only marks the latest one saved", async () => {
    let releaseFirstSave = () => {};
    const firstSave = new Promise<void>((resolve) => {
      releaseFirstSave = resolve;
    });
    const writes: string[] = [];
    const backend: BrowserPersistenceBackend = {
      load: vi.fn(async () => null),
      save: vi.fn(async (serialized) => {
        writes.push(JSON.parse(serialized).sheets.sheet1.name as string);
        if (writes.length === 1) await firstSave;
      }),
    };
    const saveStates: string[] = [];
    const coordinator = new PersistenceCoordinator({
      backend,
      onSaveStateChange: (state) => saveStates.push(state),
    });

    coordinator.replace(createState("first"));
    await vi.waitFor(() => expect(writes).toEqual(["first"]));
    coordinator.replace(createState("latest"));
    releaseFirstSave();
    await coordinator.waitForIdle();

    expect(writes).toEqual(["first", "latest"]);
    expect(saveStates).toEqual(["saving", "saving", "saved"]);
  });

  it("reports a durable write failure", async () => {
    const onSaveFailure = vi.fn();
    const onSaveStateChange = vi.fn();
    const coordinator = new PersistenceCoordinator({
      backend: {
        load: vi.fn(async () => null),
        save: vi.fn(async () => {
          throw new Error("quota");
        }),
      },
      onSaveFailure,
      onSaveStateChange,
    });

    coordinator.replace(createState("failed"));
    await coordinator.waitForIdle();

    expect(onSaveFailure).toHaveBeenCalledTimes(1);
    expect(onSaveStateChange).toHaveBeenLastCalledWith("error");
  });

  it("falls back to a small localStorage recovery copy after a backend failure", async () => {
    const onSaveFailure = vi.fn();
    const onSaveStateChange = vi.fn();
    const setItem = vi.fn();
    const coordinator = new PersistenceCoordinator({
      backend: {
        load: vi.fn(async () => null),
        save: vi.fn(async () => {
          throw new Error("IndexedDB is blocked");
        }),
      },
      legacyStorage: {
        getItem: vi.fn(() => null),
        setItem,
      },
      onSaveFailure,
      onSaveStateChange,
    });

    coordinator.replace(createState("fallback"));
    await coordinator.waitForIdle();

    expect(setItem).toHaveBeenCalledTimes(2);
    expect(setItem).toHaveBeenCalledWith("msheet-data", expect.any(String));
    expect(setItem).toHaveBeenCalledWith(
      "msheet-data-recovery-authoritative",
      "1",
    );
    expect(JSON.parse(setItem.mock.calls[0]?.[1] as string).sheets.sheet1.name)
      .toBe("fallback");
    expect(onSaveFailure).not.toHaveBeenCalled();
    expect(onSaveStateChange).toHaveBeenLastCalledWith("saved");
  });

  it("reloads an authoritative recovery copy instead of stale IndexedDB data", async () => {
    const values = new Map<string, string>();
    const backend: BrowserPersistenceBackend = {
      load: vi.fn(async () => JSON.stringify(createState("old-primary"))),
      save: vi.fn(async () => {
        throw new Error("IndexedDB is temporarily unavailable");
      }),
    };
    const legacyStorage = {
      getItem: vi.fn((key: string) => values.get(key) ?? null),
      setItem: vi.fn((key: string, value: string) => {
        values.set(key, value);
      }),
    };
    const coordinator = new PersistenceCoordinator({ backend, legacyStorage });

    coordinator.replace(createState("new-fallback"));
    await coordinator.waitForIdle();

    await expect(coordinator.load()).resolves.toEqual(createState("new-fallback"));
    expect(values.get("msheet-data-recovery-authoritative")).toBe("1");
  });

  it("returns IndexedDB to authority after it accepts a newer save", async () => {
    const values = new Map<string, string>();
    let primaryRaw = JSON.stringify(createState("old-primary"));
    let failPrimarySave = true;
    const backend: BrowserPersistenceBackend = {
      load: vi.fn(async () => primaryRaw),
      save: vi.fn(async (serialized) => {
        if (failPrimarySave) throw new Error("IndexedDB is temporarily unavailable");
        primaryRaw = serialized;
      }),
    };
    const legacyStorage = {
      getItem: vi.fn((key: string) => values.get(key) ?? null),
      setItem: vi.fn((key: string, value: string) => {
        values.set(key, value);
      }),
    };
    const coordinator = new PersistenceCoordinator({ backend, legacyStorage });

    coordinator.replace(createState("fallback"));
    await coordinator.waitForIdle();
    failPrimarySave = false;
    coordinator.replace(createState("refreshed-primary"));
    await coordinator.waitForIdle();

    expect(values.get("msheet-data-recovery-authoritative")).toBe("0");
    await expect(coordinator.load()).resolves.toEqual(createState("refreshed-primary"));
  });
});
