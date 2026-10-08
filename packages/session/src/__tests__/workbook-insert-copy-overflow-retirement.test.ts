import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../runtime";
const cases = [
  {shift: "down", target: {row: 2, col: 3}, overflow: {row: 5, col: 3}},
  {shift: "right", target: {row: 3, col: 2}, overflow: {row: 3, col: 5}},
] as const;
const create = () => createWorkbookSession({rows: 6, cols: 6}, error => {throw error;});
async function reject(s: ReturnType<typeof create>, shift: "down" | "right") {
  const before = s.snapshot(), exported = s.exportClipboardDocuments(), publications: unknown[] = [];
  const stop = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) publications.push(snapshot.workbook);});
  try {expect(await s.execute({kind: "session.insertCopiedCells", shift})).toMatchObject({status: "rejected", code: "invalidCellShift"});} finally {stop();}
  expect(s.snapshot()).toEqual(before); expect(s.snapshot().workbook).toBe(before.workbook);
  expect(s.snapshot().clipboard).toBe(before.clipboard); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
  expect(s.exportClipboardDocuments()).toEqual(exported); expect(publications).toEqual([]);
}
it.each(cases)("rejects original occupied overflow on copied insertion $shift", async ({shift, target, overflow}) => {
  const s = create(), source = "sheet-1";
  try {
    await s.execute({kind: "cells.write", sheetId: source, writes: [{row: 0, col: 0, input: "copy source"}]});
    await s.createSheet("Target"); const destination = s.snapshot().activeSheetId;
    await s.execute({kind: "cells.write", sheetId: destination, writes: [{...target, input: "target"}, {...overflow, input: "overflow"}]});
    s.selectCell(source, {row: 0, col: 0}); expect(s.copySelection()).toMatchObject({status: "copied"}); s.selectCell(destination, target);
    await reject(s, shift);
    expect(s.snapshot().workbook.cell(source, {row: 0, col: 0})?.input).toBe("copy source");
    expect(s.snapshot().workbook.cell(destination, overflow)?.input).toBe("overflow");
  } finally {s.dispose();}
});
it.each(cases.flatMap(testCase => [false, true].map(cross => ({...testCase, cross}))))(
  "rejects original protected editable overflow on copied insertion $shift (cross-sheet: $cross)", async ({shift, target, overflow, cross}) => {
    const s = create(), source = "sheet-1";
    try {
      await s.execute({kind: "cells.write", sheetId: source, writes: [{row: 0, col: 0, input: "copy source"}]});
      if (cross) await s.createSheet("Target"); const destination = s.snapshot().activeSheetId;
      await s.execute({kind: "cells.write", sheetId: destination, writes: [{...target, input: "target lane"}]});
      expect(await s.execute({kind: "sheet.protect", sheetId: destination, definition: {
        permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, insertColumns: true, insertRows: true}, editableRanges: [{name: "Overflow input", ranges: [{start: overflow, end: overflow}], access: {kind: "open"}}],
      }})).toMatchObject({status: "committed"});
      expect(s.snapshot().workbook.cell(destination, overflow)).toBeUndefined();
      s.selectCell(source, {row: 0, col: 0}); expect(s.copySelection()).toMatchObject({status: "copied"}); s.selectCell(destination, target);
      await reject(s, shift);
      expect(s.snapshot().workbook.cell(source, {row: 0, col: 0})?.input).toBe("copy source");
    } finally {s.dispose();}
  },
);
