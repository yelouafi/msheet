import {RuntimeMsheetFormatAdapter, type RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import {expect, it, vi} from "vitest";
import {openPersistedWorkbookSession} from "../workbook-session-persistence";

it("supersedes paused snapshot preparation and drains the latest captured save after disposal", async () => {
  let release!: () => void;
  const schedule = vi.fn().mockImplementationOnce(() => new Promise<void>(resolve => {release = resolve;})).mockResolvedValue(undefined);
  const save = vi.fn(async (_raw: Uint8Array) => {}), onError = vi.fn();
  const exportDocument = vi.fn(async (_document: RuntimeWorkbookDocument) => new TextEncoder().encode("latest"));
  const owner = await openPersistedWorkbookSession({runtime: {rows: 300, cols: 1},
    backend: {load: async () => null, save}, scheduleDocumentPreparation: schedule,
    exportDocument, onError, onState: () => {}});
  await owner.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 300}, (_, row) => ({row, col: 0, input: "before"}))});
  expect(schedule).toHaveBeenCalledOnce(); expect(exportDocument).not.toHaveBeenCalled();
  await owner.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "after"}]});
  owner.dispose(); release(); await owner.flush();
  expect(exportDocument).toHaveBeenCalledOnce(); expect(save).toHaveBeenCalledExactlyOnceWith(new TextEncoder().encode("latest"), undefined);
  expect(exportDocument.mock.calls[0][0].sheets["sheet-1"].cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content).toMatchObject({input: "after"});
  expect(onError).not.toHaveBeenCalled();
});

it("reports preparation failure without writing and retries the retained latest version", async () => {
  const schedule = vi.fn().mockRejectedValueOnce(Error("yield failed")).mockResolvedValue(undefined);
  const save = vi.fn(async (_raw: Uint8Array) => {}), onError = vi.fn(), states: string[] = [];
  const owner = await openPersistedWorkbookSession({runtime: {rows: 300, cols: 1},
    backend: {load: async () => null, save}, scheduleDocumentPreparation: schedule,
    onError, onState: state => states.push(state)});
  await owner.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 300}, (_, row) => ({row, col: 0, input: "retained"}))});
  await owner.flush();
  expect(save).not.toHaveBeenCalled(); expect(states.at(-1)).toBe("error");
  expect(onError).toHaveBeenCalledExactlyOnceWith(expect.objectContaining({message: "yield failed"}));
  owner.retry(); await owner.flush();
  expect(save).toHaveBeenCalledOnce(); expect(states.at(-1)).toBe("saved");
  expect((await new RuntimeMsheetFormatAdapter({}).import(save.mock.calls[0][0])).document.sheets["sheet-1"].cells).toHaveLength(300);
  owner.dispose();
});
