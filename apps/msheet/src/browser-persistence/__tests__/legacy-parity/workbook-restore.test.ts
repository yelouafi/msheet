import {expect, it, vi} from "vitest";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";

it("persists and restores workbook state through the persistence adapter", async () => {
  let saved: string | null = null;
  const backend = {load: async () => saved, save: async (raw: string) => {saved = raw;}}, onError = vi.fn();
  const open = () => openPersistedWorkbookSession({backend, runtime: {rows: 20, cols: 10}, onError, onState: () => {}});
  const owner = await open(), sheetId = "sheet-1";
  try {
    expect((await owner.session.execute({kind: "workbook.ensureGrid", rows: 25, cols: 12})).status).toBe("committed");
    expect((await owner.session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "7"}]})).status).toBe("committed");
    expect((await owner.session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=A1+1"}]})).status).toBe("committed");
    expect((await owner.session.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}]})).status).toBe("committed");
    expect((await owner.session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}],
      condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bgColor: "#fce8e6"},
    }})).status).toBe("committed");
    await owner.flush(); expect(saved).not.toBeNull();
    const persisted = await new RuntimeMsheetFormatAdapter({}).import(new TextEncoder().encode(saved!));
    expect(persisted.document.defaultGrid).toEqual({rows: 25, cols: 12});
    const restored = await open();
    try {
      const snapshot = restored.session.snapshot().workbook;
      expect(snapshot.document().defaultGrid).toEqual({rows: 25, cols: 12});
      expect(snapshot.cell(sheetId, {row: 0, col: 0})?.input).toBe("7");
      expect(snapshot.cell(sheetId, {row: 0, col: 0})?.format).toEqual({bold: true});
      expect(snapshot.cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 8});
      expect(snapshot.sheet(sheetId).conditionalFormats).toHaveLength(1);
      expect(snapshot.document()).toEqual(owner.session.snapshot().workbook.document());
      expect(restored.session.snapshot().history.undoDepth).toBe(0);
    } finally {restored.dispose(); await restored.flush();}
    expect(onError).not.toHaveBeenCalled();
  } finally {owner.dispose(); await owner.flush();}
});
