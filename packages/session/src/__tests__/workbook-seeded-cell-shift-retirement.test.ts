import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
import {RANGE_MUTATION_CASE_SEEDS, RANGE_MUTATION_THREAD, ReplayableRangeMutationCase, seedLabel} from "./helpers/range-mutation-metamorphic";
// A new inverse edit recalculates formulas; its evaluation time/seed are not history identity.
function comparable(document: ReturnType<ReturnType<ReturnType<typeof createWorkbookSession>["snapshot"]>["workbook"]["document"]>) {
  const {evaluation: _evaluation, formulaEvaluations: _formulaEvaluations, ...results} = document.results;
  return {...document, results};
}
for (const seed of RANGE_MUTATION_CASE_SEEDS) it(`${seedLabel(seed)} original insert/delete inverse preserves rich cells and history`, async () => {
  const generated = new ReplayableRangeMutationCase(seed), vertical = generated.boolean();
  const s = createWorkbookSession({rows: 24, cols: 12}, error => {throw error;}), sheetId = "sheet-1";
  const selected = {row: 1, col: 1}, shifted = vertical ? {row: 2, col: 1} : {row: 1, col: 2};
  const axis = vertical ? "row" : "column";
  try {
    expect(await s.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{...selected, input: `seed-${seed}`}, {...shifted, input: "tail"}, {row: 0, col: 5, input: "=B2"}]},
      {kind: "cells.annotate", sheetId, writes: [{...selected, hyperlink: {kind: "external", target: "https://shift.example.test"}, note: {author: "Shift", text: `seed:${seed}`}, commentThread: RANGE_MUTATION_THREAD}]},
    ]})).toMatchObject({status: "committed"});
    await s.clearHistory(); s.selectCell(sheetId, selected); const baseline = s.snapshot();
    expect(await s.execute({kind: "session.shiftSelectionCells", axis, operation: "insert"})).toMatchObject({status: "committed"});
    const inserted = s.snapshot();
    expect(inserted.workbook.cell(sheetId, shifted)).toMatchObject({input: `seed-${seed}`, hyperlink: {target: "https://shift.example.test"}, note: {author: "Shift", text: `seed:${seed}`}, commentThread: RANGE_MUTATION_THREAD});
    expect(inserted.workbook.cell(sheetId, {row: 0, col: 5})?.input).toBe(vertical ? "=B3" : "=C2");
    expect(inserted.workbook.cell(sheetId, vertical ? {row: 3, col: 1} : {row: 1, col: 3})?.input).toBe("tail");
    expect(inserted.history).toMatchObject({undoDepth: 1, redoDepth: 0});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(baseline.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(inserted.workbook.document());
    expect(await s.execute({kind: "session.shiftSelectionCells", axis, operation: "delete"})).toMatchObject({status: "committed"});
    const deleted = s.snapshot();
    expect(comparable(deleted.workbook.document())).toEqual(comparable(baseline.workbook.document()));
    expect(s.snapshot().history).toMatchObject({undoDepth: 2, redoDepth: 0});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(inserted.workbook.document());
    expect(s.snapshot().history).toMatchObject({undoDepth: 1, redoDepth: 1});
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(deleted.workbook.document());
    expect(s.snapshot().history).toMatchObject({undoDepth: 2, redoDepth: 0});
  } finally {s.dispose();}
});
