import {expect, it, vi} from "vitest";
import {openPersistedWorkbookSession} from "../workbook-session-persistence";

it("persists table filters and undone names through the native host adapter", async () => {
  let saved: Uint8Array | null = null;
  const backend = {load: async () => saved, save: async (raw: Uint8Array) => {saved = raw;}};
  const onError = vi.fn();
  const open = () => openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}});
  const owner = await open();
  const sheetId = "sheet-1", tableId = "table-1";
  try {
    await owner.session.execute({kind: "cells.editMany", sheetId, writes: [{row: 0, col: 0, input: "Product"}, {row: 0, col: 1, input: "Amount"}]});
    expect((await owner.session.execute({kind: "table.create", sheetId, name: "SalesData", start: {row: 0, col: 0}, end: {row: 2, col: 1}})).status).toBe("committed");
    await owner.flush(); expect(saved).not.toBeNull();
    const created = await open();
    try {expect(created.session.snapshot().workbook.tables[tableId]).toMatchObject({name: "SalesData", sheetId});}
    finally {created.dispose(); await created.flush();}
    expect((await owner.session.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {0: {type: "equals", value: "Tea"}}})).status).toBe("committed");
    await owner.flush();
    const before = owner.session.snapshot().workbook.document(), filteredTable = before.tables[tableId];
    const filtered = await open();
    try {expect(filtered.session.snapshot().workbook.tables[tableId]).toEqual(filteredTable);}
    finally {filtered.dispose(); await filtered.flush();}
    expect((await owner.session.execute({kind: "table.rename", tableId, name: "RenamedSales"})).status).toBe("committed");
    await owner.flush();
    const renamed = await open();
    try {expect(renamed.session.snapshot().workbook.tables[tableId].name).toBe("RenamedSales");}
    finally {renamed.dispose(); await renamed.flush();}
    await owner.session.undo(); await owner.flush();
    expect(owner.session.snapshot().workbook.document()).toEqual(before);
    const restored = await open();
    try {
      expect(restored.session.snapshot().workbook.tables[tableId]).toEqual(filteredTable);
      expect(restored.session.snapshot().workbook.document()).toEqual(before);
      expect(Object.values(restored.session.snapshot().workbook.tables).some(table => table.name === "RenamedSales")).toBe(false);
      expect(restored.session.snapshot().history.undoDepth).toBe(0);
    } finally {restored.dispose(); await restored.flush();}
    expect(onError).not.toHaveBeenCalled();
  } finally {owner.dispose(); await owner.flush();}
});
