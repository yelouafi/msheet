import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {getCellBorderStyle} from "@msheet/core/borders";
import {coordToLabel} from "@msheet/core/cell-address";
import {createWorkbookSession} from "../runtime";
import {RANGE_MUTATION_CASE_SEEDS, RANGE_MUTATION_THREAD, ReplayableRangeMutationCase, seedLabel} from "./helpers/range-mutation-metamorphic";
const modes = ["values", "formula", "formats", "validation", "column-width"] as const;
RANGE_MUTATION_CASE_SEEDS.forEach((seed, index) => {
  const mode = modes[index]!;
  it(`${seedLabel(seed)} original paste-special mode=${mode} preserves ownership and history`, async () => {
    const generated = new ReplayableRangeMutationCase(seed), sourceValue = generated.integer(2, 9);
    const s = createWorkbookSession({rows: 24, cols: 12}, error => {throw error;}), sheetId = "sheet-1";
    const target = {row: 4, col: 4}, sourceCoord = mode === "formula" || mode === "formats" ? {row: 0, col: 1} : {row: 0, col: 0};
    try {
      expect(await s.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: String(sourceValue)}, {row: 0, col: 1, input: "=A1*2"}]},
        {kind: "cells.annotate", sheetId, writes: [{row: 0, col: 1, hyperlink: {kind: "external", target: "https://source.example.test"}}]},
        {kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {bgColor: "#bfdbfe", bold: true}}]},
        {kind: "cells.borders", sheetId, writes: [{row: 0, col: 1, side: "right", style: {color: "#2563eb", lineStyle: "solid", width: 3}}]},
        {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {kind: "list", source: {kind: "literal", values: [String(sourceValue)]}}, invalidBehavior: "reject", allowBlank: true}},
        {kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: 173}]},
      ]})).toMatchObject({status: "committed"});
      s.selectCell(sheetId, sourceCoord); expect(s.copySelection()).toMatchObject({status: "copied"});
      expect(await s.execute({kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId, writes: [{row: target.row, col: target.col - 1, input: String(sourceValue + 1)}, {...target, input: "10"}]},
        {kind: "cells.annotate", sheetId, writes: [{...target, hyperlink: {kind: "external", target: "https://destination.example.test"}, note: {author: "Lin", text: "destination note"}, commentThread: RANGE_MUTATION_THREAD}]},
        {kind: "cells.format", sheetId, writes: [{...target, format: {italic: true, textColor: "#166534"}}]},
        {kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: target.col, size: 81}]},
      ]})).toMatchObject({status: "committed"});
      await s.clearHistory(); s.selectCell(sheetId, target); const before = s.snapshot();
      expect(await s.pasteSpecial({mode, operation: mode === "values" ? "add" : "none", skipBlanks: generated.boolean(), transpose: generated.boolean()})).toMatchObject({status: "committed"});
      const pasted = s.snapshot().workbook.cell(sheetId, target)!;
      if (mode === "values") {
        expect(pasted).toMatchObject({
          input: String(10 + sourceValue),
          format: { italic: true, textColor: "#166534" },
          hyperlink: { target: "https://destination.example.test" },
          note: { author: "Lin", text: "destination note" },
          commentThread: RANGE_MUTATION_THREAD,
        });
      } else if (mode === "formula") {
        expect(pasted).toMatchObject({
          input: `=${coordToLabel({ row: target.row, col: target.col - 1 })}*2`,
          format: { italic: true, textColor: "#166534" },
          hyperlink: { target: "https://destination.example.test" },
          note: { author: "Lin", text: "destination note" },
          commentThread: RANGE_MUTATION_THREAD,
        });
      } else if (mode === "formats") {
        expect(pasted).toMatchObject({
          input: "10",
          format: { bgColor: "#bfdbfe", bold: true },
          hyperlink: { target: "https://destination.example.test" },
          note: { author: "Lin", text: "destination note" },
          commentThread: RANGE_MUTATION_THREAD,
        });
        expect(getCellBorderStyle(
          s.snapshot().workbook.sheet(sheetId).borderEdges,
          target.row,
          target.col,
          "right",
        )).toMatchObject({ color: "#2563eb", width: 3 });
      } else if (mode === "validation") {
        expect(pasted).toMatchObject({
          input: "10",
          format: { italic: true, textColor: "#166534" },
          hyperlink: { target: "https://destination.example.test" },
          note: { author: "Lin", text: "destination note" },
          commentThread: RANGE_MUTATION_THREAD,
        });
        expect(s.snapshot().workbook.dataValidation(sheetId, target)?.rule.condition)
          .toMatchObject({ kind: "list" });
      } else {
        expect(pasted).toMatchObject({
          input: "10",
          note: { author: "Lin", text: "destination note" },
          commentThread: RANGE_MUTATION_THREAD,
        });
        expect(s.snapshot().workbook.sheet(sheetId).columnWidths[target.col]).toBe(173);
      }

      const after = s.snapshot();
      expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
      expect(after.clipboard).toBe(before.clipboard); expect(after.clipboardOverlayVisible).toBe(false);
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(s.snapshot().history).toMatchObject({undoDepth: 0, redoDepth: 1});
      if (mode === "column-width") expect(s.snapshot().workbook.sheet(sheetId).columnWidths[target.col]).toBe(81);
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
      expect(s.snapshot().history).toMatchObject({undoDepth: 1, redoDepth: 0});
      if (mode === "column-width") expect(s.snapshot().workbook.sheet(sheetId).columnWidths[target.col]).toBe(173);
    } finally {s.dispose();}
  });
});
it.each([false, true])("Paste Special imported=%s dismisses only its submitted copy outline", async imported => {
  const s = createWorkbookSession({rows: 24, cols: 12}, error => {throw error;}), id = "sheet-1";
  const options = {mode: "values" as const, operation: "none" as const, skipBlanks: false, transpose: false};
  try {
    await s.pasteText("7"); s.selectCell(id, {row: 0, col: 0}); s.copySelection();
    const documents = s.exportClipboardDocuments();
    s.selectCell(id, {row: 2, col: 2});
    expect(await (imported ? s.pasteSpecialDocuments(documents, options) : s.pasteSpecial(options))).toMatchObject({status: "committed"});
    expect(s.snapshot().clipboardOverlayVisible).toBe(false);
    s.selectCell(id, {row: 0, col: 0}); s.copySelection(); s.selectCell(id, {row: 4, col: 4});
    const pending = imported ? s.pasteSpecialDocuments(documents, options) : s.pasteSpecial(options);
    s.selectCell(id, {row: 0, col: 0}); s.copySelection(); const newer = s.snapshot().clipboard;
    expect(await pending).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(id, {row: 4, col: 4})?.input).toBe("7");
    expect(s.snapshot().clipboard).toBe(newer); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  } finally {s.dispose();}
});
