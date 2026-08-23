import { describe, expect, it, vi } from "vitest";
import type { CellData } from "@msheet/core/types";
import { WorkbookKernel } from "../WorkbookKernel";
import type { CellRangeSnapshot, PersistenceAdapter } from "../workbook-kernel-shared";
import type { WorkbookHistoryCheckpoint } from "../history-checkpoint";

function createHarness() {
  const save = vi.fn<PersistenceAdapter["save"]>();
  const kernel = new WorkbookKernel({
    cols: 8,
    persistence: { load: () => null, save },
    rows: 8,
  });
  const sheetId = kernel.getState().sheetOrder[0]!;
  expect(kernel.setCellInput(sheetId, 0, 0, "original")).toEqual({ ok: true });
  expect(kernel.setCellInput(sheetId, 1, 0, "=A1")).toEqual({ ok: true });
  expect(kernel.canDeleteCells(
    sheetId,
    { start: { row: 4, col: 4 }, end: { row: 4, col: 4 } },
    "left",
  )).toBe(true);
  expect(kernel.deleteCellsAvailabilityCache.size).toBe(1);

  const listener = vi.fn();
  kernel.subscribe(listener);
  save.mockClear();
  return { kernel, listener, save, sheetId };
}

function expectRejectedRestoreToBeObservationallyAtomic(
  harness: ReturnType<typeof createHarness>,
  restore: () => unknown,
) {
  const { kernel, listener, save } = harness;
  const document = kernel.createDocumentSnapshot();
  const revision = kernel.getRuntimeRevision();
  const formulaPlan = kernel.formulaRecalcPlan;
  const cacheDocument = kernel.deleteCellsAvailabilityCacheDocument;
  const cacheRevision = kernel.deleteCellsAvailabilityCacheRevision;
  const cacheEntries = [...kernel.deleteCellsAvailabilityCache];

  expect(restore).toThrow(TypeError);
  expect(kernel.createDocumentSnapshot()).toEqual(document);
  expect(kernel.getRuntimeRevision()).toBe(revision);
  expect(kernel.formulaRecalcPlan).toBe(formulaPlan);
  expect(kernel.deleteCellsAvailabilityCacheDocument).toBe(cacheDocument);
  expect(kernel.deleteCellsAvailabilityCacheRevision).toBe(cacheRevision);
  expect([...kernel.deleteCellsAvailabilityCache]).toEqual(cacheEntries);
  expect(save).not.toHaveBeenCalled();
  expect(listener).not.toHaveBeenCalled();
}

describe("snapshot restore atomicity", () => {
  it("rejects negative cell coordinates before touching runtime state", () => {
    const harness = createHarness();
    const snapshot = harness.kernel.createCellSnapshot(harness.sheetId, 0, 0);

    expectRejectedRestoreToBeObservationallyAtomic(harness, () => (
      harness.kernel.restoreCellSnapshot(harness.sheetId, -1, 0, snapshot)
    ));
  });

  it("rejects a malformed plain cell snapshot before touching document or runtime state", () => {
    const harness = createHarness();
    const malformed = {
      input: undefined,
      value: null,
    } as unknown as CellData;

    expectRejectedRestoreToBeObservationallyAtomic(harness, () => (
      harness.kernel.restoreCellSnapshot(harness.sheetId, 0, 0, malformed)
    ));
  });

  it("rejects a malformed plain range snapshot before clearing any cells", () => {
    const harness = createHarness();
    const valid = harness.kernel.createCellRangeSnapshot(harness.sheetId, {
      start: { row: 0, col: 0 },
      end: { row: 1, col: 0 },
    });
    const malformed = {
      ...valid,
      sheetGridSizes: undefined,
    } as unknown as CellRangeSnapshot;

    expectRejectedRestoreToBeObservationallyAtomic(harness, () => (
      harness.kernel.restoreCellRangeSnapshot(malformed)
    ));
  });

  it("rejects non-canonical range cell keys before clearing any cells", () => {
    const harness = createHarness();
    const valid = harness.kernel.createCellRangeSnapshot(harness.sheetId, {
      start: { row: 0, col: 0 },
      end: { row: 1, col: 0 },
    });
    const malformed: CellRangeSnapshot = {
      ...valid,
      cells: {
        ...valid.cells,
        "0,0,junk": valid.cells["0,0"]!,
      },
    };

    expectRejectedRestoreToBeObservationallyAtomic(harness, () => (
      harness.kernel.restoreCellRangeSnapshot(malformed)
    ));
  });

  it("rejects forged and foreign history checkpoints atomically", () => {
    const harness = createHarness();
    const foreign = new WorkbookKernel({ cols: 8, persistence: null, rows: 8 })
      .captureDocumentHistoryCheckpoint();
    const forged = Object.freeze({}) as WorkbookHistoryCheckpoint;
    const document = harness.kernel.createDocumentSnapshot();
    const revision = harness.kernel.getRuntimeRevision();

    expect(harness.kernel.restoreHistoryCheckpoint(foreign)).toBe(false);
    expect(harness.kernel.restoreHistoryCheckpoint(forged)).toBe(false);
    expect(harness.kernel.createDocumentSnapshot()).toEqual(document);
    expect(harness.kernel.getRuntimeRevision()).toBe(revision);
    expect(harness.save).not.toHaveBeenCalled();
    expect(harness.listener).not.toHaveBeenCalled();
  });
});
