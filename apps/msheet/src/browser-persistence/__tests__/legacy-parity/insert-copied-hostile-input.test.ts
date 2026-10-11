import {expect, it, vi} from "vitest";
import type {WorkbookSessionCommand} from "@msheet/session/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";
const malformed = ["null input", "missing reference host", "invalid authored reference host", "unknown field"] as const;
const hostile = ["top-level key enumeration", "revoked outer proxy", "reference-origin getter", "reference-origin host getter", "reference-origin range getter",
  "nested range coordinate getter", "destination-writes getter", "nested destination-write getter", "destination-metadata getter", "nested destination-metadata getter",
  "placement getter", "nested placement getter"] as const;
const modern = ["source getter", "target-start getter", "target-row getter", "forged source", "bad shift", "overwrite extra field"] as const;
it.each(malformed)("runtime-rejects %s atomically", async label => {await verify(label);});
it.each(hostile)("runtime-totalizes a hostile %s without mutation or publication", async label => {await verify(label);});
it.each(modern)("rejects malformed captured insertion %s without publication or save", async label => {await verify(label);});
async function verify(label: typeof malformed[number] | typeof hostile[number] | typeof modern[number]) {
  let saved: Uint8Array | null = null;
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {saved = raw;})}, onError = vi.fn();
  const owner = await openPersistedWorkbookSession({backend, runtime: {rows: 8, cols: 8}, onError, onState: () => {}}), session = owner.session;
  const getter = vi.fn(() => {throw Error("hostile placement field");});
  const property = (value: object, key: string) => Object.defineProperty(value, key, {enumerable: true, get: getter});
  try {
    const id = session.snapshot().activeSheetId;
    expect((await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "source"}]})).status).toBe("committed");
    await owner.flush();
    const range = {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, source = session.snapshot().workbook.captureRange(id, range);
    const base = {kind: "range.paste", source, targetSheetId: id, targetStart: {row: 4, col: 4}, targetPlacement: {kind: "insertCells", shift: "down"}};
    // The former reference/write/metadata envelopes are prohibited public input.
    // Retain their hostile shapes to verify rejection without evaluating accessors.
    let input: unknown, expected = "invalidCommand";
    switch (label) {
      case "null input": input = null; break;
      case "missing reference host": input = {...base, referenceOrigin: {sheetName: "", range: {}}}; expected = "invalidRangePaste"; break;
      case "invalid authored reference host": input = {...base, referenceOrigin: {sheetName: "Sheet1", authoredSheetName: "", range}}; expected = "invalidRangePaste"; break;
      case "unknown field": input = {...base, extra: true}; expected = "invalidRangePaste"; break;
      case "top-level key enumeration": input = new Proxy(base, {ownKeys() {throw Error("hostile top-level envelope");}}); break;
      case "revoked outer proxy": {const proxy = Proxy.revocable(base, {}); proxy.revoke(); input = proxy.proxy; break;}
      case "reference-origin getter": input = property({...base}, "referenceOrigin"); break;
      case "reference-origin host getter": input = {...base, referenceOrigin: property({range}, "sheetName")}; break;
      case "reference-origin range getter": input = {...base, referenceOrigin: property({sheetName: "Sheet1"}, "range")}; break;
      case "nested range coordinate getter": input = {...base, referenceOrigin: {sheetName: "Sheet1", range: property({end: range.end}, "start")}}; break;
      case "destination-writes getter": input = property({...base}, "targetWrites"); break;
      case "nested destination-write getter": input = {...base, targetWrites: [property({}, "kind")]}; break;
      case "destination-metadata getter": input = property({...base}, "targetMetadataPlan"); break;
      case "nested destination-metadata getter": input = {...base, targetMetadataPlan: property({conditionalFormats: [], dataValidationRules: [], targetCoords: [], targetRanges: []}, "borderPatches")}; break;
      case "placement getter": input = property({...base}, "targetPlacement"); break;
      case "nested placement getter": input = {...base, targetPlacement: property({kind: "insertCells"}, "shift")}; break;
      case "source getter": input = property({...base}, "source"); break;
      case "target-start getter": input = property({...base}, "targetStart"); break;
      case "target-row getter": input = {...base, targetStart: property({col: 4}, "row")}; break;
      case "forged source": input = {...base, source: JSON.parse(JSON.stringify(source))}; expected = "invalidRangePaste"; break;
      case "bad shift": input = {...base, targetPlacement: {kind: "insertCells", shift: "left"}}; expected = "invalidRangePaste"; break;
      case "overwrite extra field": input = {...base, targetPlacement: {kind: "overwrite", shift: "down"}}; expected = "invalidRangePaste"; break;
    }
    const before = session.snapshot(), document = before.workbook.document(), savedBefore = saved, saveCount = backend.save.mock.calls.length;
    const listener = vi.fn(), stop = session.subscribe(listener);
    try {
      expect(await session.execute(input as WorkbookSessionCommand)).toMatchObject({status: "rejected", code: expected});
      await owner.flush();
      expect(session.snapshot()).toBe(before); expect(session.snapshot().workbook.document()).toEqual(document);
      expect(session.snapshot().workbook.revision).toBe(before.workbook.revision);
      expect(listener).not.toHaveBeenCalled(); expect(backend.save).toHaveBeenCalledTimes(saveCount); expect(saved).toBe(savedBefore);
      expect(getter).not.toHaveBeenCalled(); expect(onError).not.toHaveBeenCalled();
    } finally {stop();}
  } finally {owner.dispose(); await owner.flush();}
}
