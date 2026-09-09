import {expect, it, vi} from "vitest";
import {SpreadsheetEngine} from "@msheet/workbook";
import {loadLegacyWorkbookSave} from "../legacy-workbook-save";
import {openPersistedWorkbookSession} from "../workbook-session-persistence";
function legacy(value = "42") {
  const engine = new SpreadsheetEngine({persistence: null});
  engine.setCellInput(engine.getState().sheetOrder[0]!, 0, 0, value);
  return JSON.stringify({...engine.createPersistedState(), activeSheetId: "obsolete-session-navigation"});
}
function recovery(raw: string | null, authority = "0") {
  return {getItem: vi.fn((key: string) => key === "msheet-data" ? raw : key === "msheet-data-recovery-authoritative" ? authority : null)};
}
it("honors recovery authority without reading or writing the stale primary", async () => {
  const primary = {load: vi.fn(async () => legacy("1"))};
  const result = JSON.parse((await loadLegacyWorkbookSave(primary, recovery(legacy("2"), "1")))!);
  expect(result.version).toBe(0); expect(result.workbook.activeSheetId).toBeUndefined();
  expect(JSON.stringify(result.workbook)).toContain('"input":"2"');
  expect(primary.load).not.toHaveBeenCalled();
});
it("uses the primary before fallback and never masks corrupt or unreadable authoritative data", async () => {
  const primary = {load: vi.fn(async (): Promise<string | null> => legacy("1"))};
  const backup = recovery(legacy("2"));
  expect(await loadLegacyWorkbookSave(primary, backup)).toContain('"input":"1"');
  primary.load.mockResolvedValueOnce(null);
  expect(await loadLegacyWorkbookSave(primary, backup)).toContain('"input":"2"');
  primary.load.mockResolvedValueOnce("{broken");
  await expect(loadLegacyWorkbookSave(primary, backup)).rejects.toThrow();
  primary.load.mockRejectedValueOnce(Error("read failed"));
  await expect(loadLegacyWorkbookSave(primary, backup)).rejects.toThrow("read failed");
  await expect(loadLegacyWorkbookSave(primary, recovery(null, "1"))).rejects.toThrow("missing");
  await expect(loadLegacyWorkbookSave(primary, recovery("{broken", "1"))).rejects.toThrow();
  await expect(loadLegacyWorkbookSave(primary, undefined, 10)).rejects.toThrow("byte limit");
});
it("saves native v2 before returning migrated content and does not repeat migration", async () => {
  let raw: string | null = null;
  const backend = {load: vi.fn(async () => raw), save: vi.fn(async (value: string) => {raw = value;})};
  const source = legacy("=1+2"), oldBackend = {load: vi.fn(async () => source)};
  const options = {backend, runtime: {}, onError: vi.fn(), onState: vi.fn(), loadLegacy: vi.fn(() => loadLegacyWorkbookSave(oldBackend))};
  const first = await openPersistedWorkbookSession(options);
  expect(first.migratedLegacy).toBe(true);
  const sheetId = first.session.snapshot().activeSheetId;
  expect(first.session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 3});
  expect(first.session.snapshot().history.undoDepth).toBe(0);
  expect(JSON.parse(raw!).version).toBe(2); expect(options.onState).toHaveBeenLastCalledWith("saved");
  first.dispose();
  const second = await openPersistedWorkbookSession(options);
  expect(second.migratedLegacy).toBe(false); expect(options.loadLegacy).toHaveBeenCalledOnce();
  expect(backend.save).toHaveBeenCalledOnce(); second.dispose();
});
it("exposes migrated content and retry on save failure while preserving legacy input", async () => {
  const source = legacy(), backend = {load: vi.fn(async () => null), save: vi.fn(async (_value: string) => {})};
  backend.save.mockRejectedValueOnce(Error("quota"));
  const onState = vi.fn(), onError = vi.fn();
  const persistence = await openPersistedWorkbookSession({backend, runtime: {}, onState, onError,
    loadLegacy: () => loadLegacyWorkbookSave({load: async () => source})});
  expect(onState).toHaveBeenLastCalledWith("error"); expect(onError).toHaveBeenCalledOnce();
  expect(persistence.migratedLegacy).toBe(true);
  persistence.retry(); await persistence.flush(); expect(onState).toHaveBeenLastCalledWith("saved");
  expect(backend.save).toHaveBeenCalledTimes(2); persistence.dispose();
});
it("does not consult legacy data when a target exists, including an invalid target", async () => {
  const loadLegacy = vi.fn(async () => legacy()), save = vi.fn();
  await expect(openPersistedWorkbookSession({backend: {load: async () => "{broken", save}, runtime: {}, onError: vi.fn(), onState: vi.fn(), loadLegacy})).rejects.toThrow();
  expect(loadLegacy).not.toHaveBeenCalled(); expect(save).not.toHaveBeenCalled();
});
