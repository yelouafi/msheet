import {expect, it, vi} from "vitest";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";

it("lets debounced persistence adapters defer whole-workbook snapshots", async () => {
  let saved: string | null = null, scheduled: (() => void) | null = null;
  const adapter = new RuntimeMsheetFormatAdapter({});
  const exportDocument = vi.fn(async (document: Parameters<typeof adapter.export>[0]) => (await adapter.export(document)).bytes);
  const onError = vi.fn();
  const owner = await openPersistedWorkbookSession({runtime: {rows: 20, cols: 10}, backend: {load: async () => null, save: async raw => {saved = raw;}},
    exportDocument, scheduleSave: save => {scheduled = save;}, onError, onState: () => {}});
  try {
    expect((await owner.session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "latest"}]})).status).toBe("committed");
    expect(saved).toBeNull();
    expect(scheduled).not.toBeNull();
    expect(exportDocument).not.toHaveBeenCalled();
    (scheduled as unknown as () => void)();
    await owner.flush();
    expect(exportDocument).toHaveBeenCalledOnce();
    expect(exportDocument.mock.calls[0][0].sheets["sheet-1"].cells).toMatchObject([{row: 0, col: 0, data: {content: {input: "latest"}}}]);
    expect(saved).toBe(new TextDecoder().decode(await exportDocument.mock.results[0].value));
    const restored = await openPersistedWorkbookSession({runtime: {}, backend: {load: async () => saved, save: async () => {}}, onError, onState: () => {}});
    try {expect(restored.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("latest");}
    finally {restored.dispose(); await restored.flush();}
    expect(onError).not.toHaveBeenCalled();
  } finally {owner.dispose(); await owner.flush();}
});
