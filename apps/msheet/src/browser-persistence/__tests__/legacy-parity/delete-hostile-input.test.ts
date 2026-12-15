import {expect, it, vi} from "vitest";
import type {WorkbookSessionCommand} from "@msheet/session/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";

type Base = {kind: "range.shiftCells"; sheetId: string; operation: "delete"; axis: "row"; range: {start: {row: number; col: number}; end: {row: number; col: number}}};
const hostile = ["null", "unknown key", "diagonal axis", "top-level keys", "revoked outer proxy", "sheet getter", "range getter", "nested range getter", "axis getter"] as const;
async function verify(label: typeof hostile[number] | "__proto__" | "constructor" | "toString", inherited = false) {
  let saved: Uint8Array | null = null;
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {saved = raw;})}, onError = vi.fn();
  const owner = await openPersistedWorkbookSession({backend, runtime: {rows: 8, cols: 8}, onError, onState: () => {}}), session = owner.session;
  const getter = vi.fn(() => {throw Error("hostile getter");});
  try {
    const sheetId = session.snapshot().activeSheetId;
    if (!inherited) expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "remove"}]})).status).toBe("committed");
    await owner.flush();
    const base: Base = {kind: "range.shiftCells", sheetId: inherited ? label : sheetId, operation: "delete", axis: "row", range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}};
    let input: unknown = base;
    if (!inherited) switch (label) {
      case "null": input = null; break;
      case "unknown key": input = {...base, extra: true}; break;
      case "diagonal axis": input = {...base, axis: "diagonal"}; break;
      case "top-level keys": input = new Proxy(base, {ownKeys: () => {throw Error("hostile keys");}}); break;
      case "revoked outer proxy": {const value = Proxy.revocable(base, {}); value.revoke(); input = value.proxy; break;}
      case "sheet getter": input = Object.defineProperty({...base}, "sheetId", {enumerable: true, get: getter}); break;
      case "range getter": input = Object.defineProperty({...base}, "range", {enumerable: true, get: getter}); break;
      case "nested range getter": input = {...base, range: Object.defineProperty({end: base.range.end}, "start", {enumerable: true, get: getter})}; break;
      case "axis getter": input = Object.defineProperty({...base}, "axis", {enumerable: true, get: getter}); break;
    }
    const before = session.snapshot(), document = before.workbook.document(), saveCount = backend.save.mock.calls.length, stored = saved, listener = vi.fn(), unsubscribe = session.subscribe(listener);
    try {
      const result = await session.execute(input as WorkbookSessionCommand);
      expect(result).toMatchObject({status: "rejected", code: inherited || label === "unknown key" || label === "diagonal axis" ? "invalidCellShift" : "invalidCommand"});
      if (inherited) expect(result).toMatchObject({message: "The worksheet does not exist."});
      await owner.flush();
      expect(session.snapshot()).toBe(before); expect(session.snapshot().workbook.document()).toEqual(document);
      expect(listener).not.toHaveBeenCalled(); expect(backend.save).toHaveBeenCalledTimes(saveCount); expect(saved).toBe(stored);
      expect(getter).not.toHaveBeenCalled(); expect(onError).not.toHaveBeenCalled();
    } finally {unsubscribe();}
  } finally {owner.dispose(); await owner.flush();}
}
it.each(hostile)("rejects hostile %s deletion input without publication or native save", async label => {await verify(label);});
it.each(["__proto__", "constructor", "toString"] as const)("rejects inherited worksheet identity %s without publication or native save", async label => {await verify(label, true);});
