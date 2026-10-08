import {expect, it, vi} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {VersionStore} from "../internal/version-store";
import {ownData} from "../internal/owned-data";
import {prepareWorkbookCommand} from "../prepare-command";
import {createFormulaEnvironment} from "../formula-environment";
import {readStoredCell} from "../internal/cell-store";

it("installs the exact prepared structured deletion without enumerating owner collections", async () => {
  const runtime = new WorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1", ownerId = "sheet-2";
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: ["First", "Removed", "Last"].map((input, index) =>
      ({row: 1, col: index + 1, input}))})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "T", start: {row: 1, col: 1}, end: {row: 2, col: 3}})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.create", name: "Sheet2"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: ownerId, writes: [{row: 0, col: 0, input: "=T[Removed]"}]})).status).toBe("committed");
    // The new application boundary installs a complete immutable candidate;
    // reference rewriting and owner discovery belong to preparation.
    const store = new VersionStore(runtime.read().state, () => {}), before = store.read();
    const candidate = prepareWorkbookCommand(before, ownData({kind: "range.shiftCells", sheetId,
      operation: "delete", axis: "column", range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}), createFormulaEnvironment([]));
    expect(candidate.status).toBe("prepared");
    if (candidate.status !== "prepared") throw Error(JSON.stringify(candidate));
    const state = ownData(candidate.state), document = state.document;
    const owners = new Set<object>([document.sheets, document.tables, document.namedRanges,
      before.state.document.sheets, before.state.document.tables, before.state.document.namedRanges]);
    const keys = Object.keys, values = Object.values, entries = Object.entries, ownKeys = Reflect.ownKeys;
    const guard = (value: object) => {if (owners.has(value)) throw Error("owner collection was enumerated during installation");};
    const spies = [
      vi.spyOn(Object, "keys").mockImplementation(value => {guard(value); return keys(value);}),
      vi.spyOn(Object, "values").mockImplementation(value => {guard(value); return values(value);}),
      vi.spyOn(Object, "entries").mockImplementation(value => {guard(value); return entries(value);}),
      vi.spyOn(Reflect, "ownKeys").mockImplementation(value => {guard(value); return ownKeys(value);}),
    ];
    let published: ReturnType<typeof store.publish>;
    try {published = store.publish(store.prepare(before, state));}
    finally {for (const spy of spies) spy.mockRestore();}
    expect(published.ok).toBe(true);
    if (!published.ok) throw Error(published.reason);
    expect(store.read().state).toBe(state);
    expect(readStoredCell(document.sheets[ownerId].cells, 0, 0)).toMatchObject({present: true, value: {content: {kind: "formula", formula: "=#REF!"}}});
    expect(readStoredCell(before.state.document.sheets[ownerId].cells, 0, 0)).toMatchObject({present: true, value: {content: {formula: "=T[Removed]"}}});
    expect(store.restore(published.commit.history, "undo").ok).toBe(true);
    expect(store.read().state).toBe(before.state);
    expect(store.restore(published.commit.history, "redo").ok).toBe(true);
    expect(store.read().state).toBe(state);
  } finally {runtime.dispose();}
});
