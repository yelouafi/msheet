import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("@msheet/session", () => {throw Error("Use current session entry");});
import {getWorkbookCellShiftReadModel} from "@msheet/session/runtime";
import {openPersistedWorkbookSession} from "../../workbook-session-persistence";
it.each(["conditional-format", "data-validation"] as const)("saves distinct table contexts for the original shared %s deletion rule", async ownerKind => {
  let saved: string | null = null;
  const report = vi.fn(), backend = {load: async () => saved, save: vi.fn(async (raw: string) => {saved = raw;})};
  const owner = await openPersistedWorkbookSession({backend, runtime: {rows: 6, cols: 10}, onError: report, onState: () => {}}), s = owner.session, sheetId = "sheet-1";
  try {
    const start = {row: 2, col: 1}, ranges = [{start, end: {row: 2, col: 7}}];
    expect(await s.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [1, 5].flatMap(col => ["First", "Removed", "Last"].map((input, index) => ({row: 1, col: col + index, input})))},
      {kind: "table.create", sheetId, name: "T", start: {row: 1, col: 1}, end: {row: 2, col: 3}, hasHeaders: true},
      {kind: "table.create", sheetId, name: "U", start: {row: 1, col: 5}, end: {row: 2, col: 7}, hasHeaders: true},
      ownerKind === "conditional-format" ? {kind: "conditionalFormat.create", sheetId, definition: {ranges, condition: {type: "formula", formula: "=[@Removed]>0"}, format: {bold: true}}}
        : {kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "customFormula", formula: "=[@Removed]>0", formulaAnchor: start}, allowBlank: true, invalidBehavior: "reject"}},
    ]})).toMatchObject({status: "committed"});
    await s.clearHistory(); s.select(sheetId, {activeCell: {row: 1, col: 2}, ranges: [{start: {row: 1, col: 2}, end: {row: 2, col: 2}}]}); s.copySelection();
    await owner.flush(); backend.save.mockClear(); const before = s.snapshot(), captured = s.exportClipboardDocuments();
    await s.requestCellShiftAvailability(); await owner.flush();
    expect(getWorkbookCellShiftReadModel(s.snapshot()).options.find(option => option.axis === "column" && option.operation === "delete")?.enabled).toBe(true);
    expect(s.snapshot().workbook).toBe(before.workbook); expect(backend.save).not.toHaveBeenCalled();
    let observed = before.workbook; const revisions: number[] = [], stop = s.subscribe(snapshot => {if (snapshot.workbook !== observed) {observed = snapshot.workbook; revisions.push(observed.revision);}});
    try {
      expect(await s.execute({kind: "session.shiftSelectionCells", axis: "column", operation: "delete"})).toMatchObject({status: "committed"}); await owner.flush();
      const after = s.snapshot(); expect(backend.save).toHaveBeenCalledOnce(); expect(revisions).toEqual([before.workbook.revision + 1]);
      expect(after.selection).toEqual(before.selection); expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
      expect(after.clipboard).toBe(before.clipboard); expect(after.clipboardOverlayVisible).toBe(false); expect(s.exportClipboardDocuments()).toEqual(captured);
      await s.undo(); await owner.flush(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
      await s.redo(); await owner.flush(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
      expect(backend.save).toHaveBeenCalledTimes(3); expect(revisions).toEqual([1, 2, 3].map(offset => before.workbook.revision + offset));
      const reopened = await openPersistedWorkbookSession({backend, runtime: {}, onError: report, onState: () => {}}), target = reopened.session;
      try {
        expect(target.snapshot().workbook.document()).toEqual(after.workbook.document());
        expect(await target.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 5, input: "2"}]})).toMatchObject({status: "committed"}); await reopened.flush();
        if (ownerKind === "conditional-format") {
          for (const col of [4, 5, 6]) expect(target.snapshot().workbook.format(sheetId, {row: 2, col}).format?.bold).toBe(true);
          for (const col of [1, 2, 3]) expect(target.snapshot().workbook.format(sheetId, {row: 2, col}).format?.bold).not.toBe(true);
          expect(await target.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 5, input: "-1"}]})).toMatchObject({status: "committed"});
          for (const col of [4, 5, 6]) expect(target.snapshot().workbook.format(sheetId, {row: 2, col}).format?.bold).not.toBe(true);
        } else {
          const accepted = target.snapshot(), savedBefore = saved; backend.save.mockClear();
          expect(await target.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 5, input: "-1"}]})).toMatchObject({status: "rejected", code: "dataValidation"}); await reopened.flush();
          expect(target.snapshot().workbook).toBe(accepted.workbook); expect(target.snapshot().history).toEqual(accepted.history);
          expect(saved).toBe(savedBefore); expect(backend.save).not.toHaveBeenCalled();
          expect(await target.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "9"}]})).toMatchObject({status: "committed"});
        }
      } finally {reopened.dispose(); await reopened.flush();}
      expect(s.exportClipboardDocuments()).toEqual(captured); expect(report).not.toHaveBeenCalled();
    } finally {stop();}
  } finally {owner.dispose(); await owner.flush();}
});
