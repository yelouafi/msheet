import type {RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";
import {expect, it, vi} from "vitest";
import {openPersistedWorkbookSession} from "../workbook-session-persistence";

it.each(["flush", "dispose"] as const)("coalesces scheduled saves and %s drains them while invalidating the old callback", async operation => {
  const callbacks: (() => void)[] = [], cancel = vi.fn(), save = vi.fn(async (_raw: Uint8Array) => {});
  const exportDocument = vi.fn(async (_document: RuntimeWorkbookDocument) => new TextEncoder().encode("saved"));
  const owner = await openPersistedWorkbookSession({runtime: {}, backend: {load: async () => null, save}, exportDocument,
    scheduleSave: callback => {callbacks.push(callback); return cancel;}, onError: vi.fn(), onState: () => {}});
  try {
    for (const input of ["first", "latest"]) await owner.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});
    expect(callbacks).toHaveLength(1); expect(exportDocument).not.toHaveBeenCalled(); expect(save).not.toHaveBeenCalled();
    await owner[operation](); await owner.flush();
    expect(cancel).toHaveBeenCalledOnce(); expect(exportDocument).toHaveBeenCalledOnce();
    expect(save).toHaveBeenCalledExactlyOnceWith(new TextEncoder().encode("saved"), undefined);
    expect(exportDocument.mock.calls[0][0].sheets["sheet-1"].cells).toMatchObject([{row: 0, col: 0, data: {content: {input: "latest"}}}]);
    callbacks[0](); await owner.flush(); expect(save).toHaveBeenCalledOnce();
  } finally {owner.dispose(); await owner.flush();}
});

it("falls back to saving when the scheduler throws", async () => {
  const save = vi.fn(async (_raw: Uint8Array) => {}), onError = vi.fn();
  const owner = await openPersistedWorkbookSession({runtime: {}, backend: {load: async () => null, save},
    scheduleSave: () => {throw Error("scheduler failed");}, onError, onState: () => {}});
  try {
    expect((await owner.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "retained"}]})).status).toBe("committed");
    await owner.flush(); expect(onError).toHaveBeenCalledOnce(); expect(save).toHaveBeenCalledOnce();
  } finally {owner.dispose(); await owner.flush();}
});
