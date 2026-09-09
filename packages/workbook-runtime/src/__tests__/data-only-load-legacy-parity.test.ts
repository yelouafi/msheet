import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, importWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("ignores inherited phantom cells and owns the loaded cell container", () => {
  const source = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), id = "sheet-1";
  try {
    const before = source.snapshot(), document = JSON.parse(JSON.stringify(before.document()));
    const inheritedRead = vi.fn(() => ({row: 0, col: 0, data: {content: {kind: "literal", input: "phantom", value: "phantom"}}}));
    const prototype = {"0,0": {input: "phantom", value: "phantom"}};
    Object.defineProperty(prototype, "0", {get: inheritedRead});
    Object.setPrototypeOf(document.sheets[id].cells, prototype);
    const clean = JSON.parse(JSON.stringify(document));
    expect(clean.sheets[id].cells).toEqual([]);
    for (const input of [document, clean]) {
      const loaded = loadWorkbookRuntime(input, {}, () => {});
      expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
      try {
        const snapshot = loaded.runtime.snapshot();
        expect(Object.getPrototypeOf(snapshot.sheet(id))).toBeNull();
        expect(snapshot.cell(id, {row: 0, col: 0})).toBeUndefined();
        expect(snapshot.document().sheets[id].cells).toEqual([]);
        expect(Object.getPrototypeOf(snapshot.document().sheets[id].cells)).toBe(Array.prototype);
        expect(snapshot.document()).toEqual(before.document());
        expect(loaded.runtime.snapshot()).toBe(snapshot); expect(snapshot.revision).toBe(0);
      } finally {loaded.runtime.dispose();}
    }
    // A hole cannot be supplied by the inherited entry, even when in bounds.
    document.sheets[id].cells.length = 1;
    const rejected = loadWorkbookRuntime(document, {}, () => {});
    expect(rejected).toMatchObject({status: "rejected", code: "invalidDocument"});
    expect(rejected).not.toHaveProperty("runtime"); expect(inheritedRead).not.toHaveBeenCalled();
    expect(source.snapshot()).toBe(before); expect(before.cell(id, {row: 0, col: 0})).toBeUndefined();
  } finally {source.dispose();}
});

it.each(["symbol", "accessor", "method"] as const)("rejects %s-bearing document data without executing caller behavior", kind => {
  const source = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), id = "sheet-1";
  try {
    const before = source.snapshot(), document = JSON.parse(JSON.stringify(before.document()));
    const nested = {value: 1}, read = vi.fn(() => nested), write = vi.fn(), symbol = Symbol("nested");
    const data = document.sheets[id].columnWidths;
    if (kind === "symbol") Object.defineProperty(data, symbol, {value: nested, enumerable: true});
    if (kind === "accessor") Object.defineProperty(data, "0", {get: read, set: write, enumerable: true});
    if (kind === "method") Object.defineProperty(data, "0", {value: read, enumerable: true});
    const {results, ...authored} = document;
    for (const outcome of [loadWorkbookRuntime(document, {}, () => {}),
      importWorkbookRuntime({authored, retainedPivots: {}, evaluation: results.evaluation}, {}, () => {})]) {
      expect(outcome).toMatchObject({status: "rejected", code: "invalidDocument"});
      expect(outcome).not.toHaveProperty("runtime"); expect(Object.isFrozen(outcome)).toBe(true);
    }
    expect(read).not.toHaveBeenCalled(); expect(write).not.toHaveBeenCalled();
    expect(source.snapshot()).toBe(before); expect(before.sheet(id).columnWidths).toEqual({});
    expect(nested.value).toBe(1);
  } finally {source.dispose();}
});
