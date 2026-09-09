import {expect, it, vi} from "vitest";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";

it("persists and snapshots freeze panes on worksheets", async () => {
  let saved: string | null = null;
  const backend = {load: async () => saved, save: async (raw: string) => {saved = raw;}}, onError = vi.fn();
  const open = () => openPersistedWorkbookSession({backend, runtime: {rows: 20, cols: 10}, onError, onState: () => {}});
  const owner = await open(), sheetId = "sheet-1";
  try {
    expect((await owner.session.execute({kind: "sheet.setFreeze", sheetId, rows: 2, cols: 1})).status).toBe("committed");
    await owner.flush(); expect(saved).not.toBeNull();
    const persisted = await new RuntimeMsheetFormatAdapter({}).import(new TextEncoder().encode(saved!));
    expect(persisted.document.sheets[sheetId]).toMatchObject({frozenRows: 2, frozenColumns: 1});
    const checkpoint = owner.session.snapshot().workbook.document();
    expect(checkpoint.sheets[sheetId]).toMatchObject({frozenRows: 2, frozenColumns: 1});
    expect((await owner.session.execute({kind: "sheet.setFreeze", sheetId, rows: 0, cols: 0})).status).toBe("committed");
    expect((await owner.session.undo())?.status).toBe("committed");
    expect(owner.session.snapshot().workbook.document()).toEqual(checkpoint);
    expect(owner.session.snapshot().workbook.sheet(sheetId)).toMatchObject({frozenRows: 2, frozenColumns: 1});
    await owner.flush();
    const restored = await open();
    try {
      expect(restored.session.snapshot().workbook.sheet(sheetId)).toMatchObject({frozenRows: 2, frozenColumns: 1});
      expect(restored.session.snapshot().workbook.document()).toEqual(checkpoint);
    } finally {restored.dispose(); await restored.flush();}
    expect(onError).not.toHaveBeenCalled();
  } finally {owner.dispose(); await owner.flush();}
});
