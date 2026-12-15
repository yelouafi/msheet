import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {openPersistedWorkbookSession} from "../workbook-session-persistence";

it("saves original bulk validation replacement once and reloads all three rules", async () => {
  let saved: Uint8Array | null = null;
  const backend = {load: async () => saved, save: vi.fn(async (raw: Uint8Array) => {saved = raw;})};
  const onError = vi.fn(), open = () => openPersistedWorkbookSession({backend, runtime: {}, onError, onState: () => {}});
  const owner = await open(), seed = createWorkbookSession({rows: 20, cols: 8}, onError);
  const sheetId = "sheet-1", range = (row: number, end = row) => ({start: {row, col: 0}, end: {row: end, col: 0}});
  try {
    owner.replaceDocument(seed.snapshot().workbook.document()); seed.dispose();
    expect((await owner.session.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [range(0, 2)], condition: {kind: "list", source: {kind: "literal", values: ["old"]}}, allowBlank: true, invalidBehavior: "reject",
    }})).status).toBe("committed");
    await owner.flush(); backend.save.mockClear();
    const before = owner.session.snapshot().workbook.document();
    expect((await owner.session.execute({kind: "workbook.batch", commands: [
      {kind: "dataValidation.clearRanges", sheetId, ranges: [range(1, 2)]},
      {kind: "dataValidation.create", sheetId, definition: {ranges: [range(1)],
        condition: {kind: "list", source: {kind: "literal", values: ["new"]}}, allowBlank: true, invalidBehavior: "reject"}},
      {kind: "dataValidation.create", sheetId, definition: {ranges: [range(2)],
        condition: {kind: "boolean"}, presentation: {kind: "checkbox"}, allowBlank: true, invalidBehavior: "reject"}},
    ]})).status).toBe("committed");
    await owner.flush(); expect(backend.save).toHaveBeenCalledOnce();
    const after = owner.session.snapshot().workbook.document();
    const restored = await open();
    try {
      expect(restored.session.snapshot().workbook.document()).toEqual(after);
      const rules = restored.session.snapshot().workbook.sheet(sheetId).dataValidationRules;
      expect(rules).toHaveLength(3); expect(new Set(rules?.map(rule => rule.id)).size).toBe(3);
      expect(rules).toMatchObject([
        {ranges: [range(0)], condition: {kind: "list", source: {values: ["old"]}}},
        {ranges: [range(1)], condition: {kind: "list", source: {values: ["new"]}}},
        {ranges: [range(2)], condition: {kind: "boolean"}, presentation: {kind: "checkbox"}},
      ]);
    } finally {restored.dispose(); await restored.flush();}
    expect(backend.save).toHaveBeenCalledOnce();
    await owner.session.undo(); await owner.flush();
    expect(owner.session.snapshot().workbook.document()).toEqual(before);
    const undone = await open();
    try {expect(undone.session.snapshot().workbook.document()).toEqual(before);}
    finally {undone.dispose(); await undone.flush();}
    expect(onError).not.toHaveBeenCalled();
  } finally {seed.dispose(); owner.dispose(); await owner.flush();}
});
