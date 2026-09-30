import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookCellShiftReadModel, loadWorkbookSession} from "../runtime";

it.each((["conditional-format", "data-validation"] as const).flatMap(ownerKind => [false, true].map(agrees => ({ownerKind, agrees}))))("preserves original multi-table $ownerKind contexts (all agree: $agrees)", async ({ownerKind, agrees}) => {
    const s = createWorkbookSession({rows: 6, cols: 10}, error => {throw error;}), sheetId = "sheet-1";
    try {
      const start = {row: 2, col: 1}, ranges = [{start, end: {row: 2, col: 7}}];
      expect(await s.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId, writes: [
          ...["First", "Removed", "Last"].map((input, index) => ({row: 1, col: index + 1, input})),
          ...["First", agrees ? "Other" : "Removed", "Last"].map((input, index) => ({row: 1, col: index + 5, input})),
          ...(agrees ? [{row: 0, col: 0, input: "clipboard sentinel"}] : []),
        ]},
        {kind: "table.create", sheetId, name: "T", start: {row: 1, col: 1}, end: {row: 2, col: 3}, hasHeaders: true},
        {kind: "table.create", sheetId, name: "U", start: {row: 1, col: 5}, end: {row: 2, col: 7}, hasHeaders: true},
        ownerKind === "conditional-format"
          ? {kind: "conditionalFormat.create", sheetId, definition: {ranges, condition: {type: "formula", formula: "=[@Removed]>0"}, format: {bold: true}}}
          : {kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "customFormula", formula: "=[@Removed]>0", formulaAnchor: start}, allowBlank: true, invalidBehavior: "reject"}},
      ]})).toMatchObject({status: "committed"});
      const rules = () => (ownerKind === "conditional-format" ? s.snapshot().workbook.sheet(sheetId).conditionalFormats : s.snapshot().workbook.sheet(sheetId).dataValidationRules) ?? [];
      const ruleId = rules()[0].id;
      await s.clearHistory();
      const deletion = {activeCell: {row: 1, col: 2}, ranges: [{start: {row: 1, col: 2}, end: {row: 2, col: 2}}]};
      if (agrees) s.selectCell(sheetId, {row: 0, col: 0}); else s.select(sheetId, deletion);
      expect(s.copySelection()).toMatchObject({status: "copied"});
      s.select(sheetId, deletion);
      const initial = s.snapshot(), captured = s.exportClipboardDocuments();
      await s.requestCellShiftAvailability();
      expect(getWorkbookCellShiftReadModel(s.snapshot()).options.find(option => option.axis === "column" && option.operation === "delete")?.enabled).toBe(true);
      expect(s.snapshot().workbook).toBe(initial.workbook);
      const before = s.snapshot(), documents: unknown[] = []; let last = before.workbook;
      const stop = s.subscribe(snapshot => {if (snapshot.workbook !== last) {last = snapshot.workbook; documents.push(last.document());}});
      try {
        expect(await s.execute({kind: "session.shiftSelectionCells", axis: "column", operation: "delete"})).toMatchObject({status: "committed"});
        const after = s.snapshot();
        expect(after.selection).toEqual(before.selection);
        expect(after.clipboard).toBe(before.clipboard);
        expect(s.exportClipboardDocuments()).toEqual(captured);
        expect(rules().find(rule => rule.id === ruleId)?.condition).toMatchObject({formula: "=#REF!>0"});
        expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
        expect(after.clipboardOverlayVisible).toBe(false);
        expect(documents).toEqual([after.workbook.document()]);
        expect(after.workbook.revision).toBe(before.workbook.revision + 1);
        expect(rules()[0].ranges).toEqual([{start: {row: 2, col: 1}, end: {row: 2, col: 6}}]);
        expect(Object.values(after.workbook.tables).map(table => table.columns.map(column => column.name))).toEqual([
          ["First", "Last"], ["First", agrees ? "Other" : "Removed", "Last"],
        ]);
        await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.exportClipboardDocuments()).toEqual(captured);
        await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.exportClipboardDocuments()).toEqual(captured);
        const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(after.workbook.document())), {}, error => {throw error;});
        expect(loaded.status).toBe("loaded");
        if (loaded.status !== "loaded") throw Error("Expected reload");
        try {
          expect(loaded.session.snapshot().workbook.document()).toEqual(after.workbook.document());
          // The old engine rejected mixed contexts because it had one formula
          // string. Current historical bindings preserve each caller's meaning.
          for (const target of [s, loaded.session]) {
            expect(await target.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 5, input: "2"}]})).toMatchObject({status: "committed"});
            if (ownerKind === "conditional-format") {
              for (const col of [4, 5, 6]) expect(target.snapshot().workbook.format(sheetId, {row: 2, col}).format?.bold === true).toBe(!agrees);
              for (const col of [1, 2, 3]) expect(target.snapshot().workbook.format(sheetId, {row: 2, col}).format?.bold).not.toBe(true);
              expect(await target.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 5, input: "-1"}]})).toMatchObject({status: "committed"});
              for (const col of [4, 5, 6]) expect(target.snapshot().workbook.format(sheetId, {row: 2, col}).format?.bold).not.toBe(true);
            } else {
              expect(await target.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 4, input: "9"}, {row: 2, col: 1, input: "9"}]})).toMatchObject({status: "committed"});
              const accepted = target.snapshot();
              expect(await target.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 5, input: "-1"}]})).toMatchObject(agrees ? {status: "committed"} : {status: "rejected", code: "dataValidation"});
              if (!agrees) {
                expect(target.snapshot().workbook).toBe(accepted.workbook);
                expect(target.snapshot().history).toEqual(accepted.history);
              }
            }
          }
        } finally {loaded.session.dispose();}
        expect(before.workbook.document()).toEqual(initial.workbook.document());
        expect(s.exportClipboardDocuments()).toEqual(captured);
      } finally {stop();}
    } finally {s.dispose();}
});
