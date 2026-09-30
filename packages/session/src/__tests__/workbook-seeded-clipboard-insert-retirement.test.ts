import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
import {RANGE_MUTATION_CASE_SEEDS, RANGE_MUTATION_THREAD, ReplayableRangeMutationCase, seedLabel} from "./helpers/range-mutation-metamorphic";
import {expectCopiedCommentThread} from "./helpers/copied-comment-thread";
for (const seed of RANGE_MUTATION_CASE_SEEDS) it(`${seedLabel(seed)} original clipboard insertion retains annotations and exact history`, async () => {
  const generated = new ReplayableRangeMutationCase(seed), vertical = generated.boolean(), cut = generated.boolean();
  const s = createWorkbookSession({rows: 24, cols: 12}, error => {throw error;}), sheetId = "sheet-1";
  const source = {row: 8, col: 8}, target = {row: 1, col: 1}, shiftedTarget = vertical ? {row: 2, col: 1} : {row: 1, col: 2};
  try {
    expect(await s.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{...source, input: `insert-${seed}`}, {...target, input: "shift me"}]},
      {kind: "cells.annotate", sheetId, writes: [
        {...source, hyperlink: {kind: "external", target: "https://insert.example.test"}, note: {author: "Insert", text: `seed:${seed}`}, commentThread: RANGE_MUTATION_THREAD},
        {...target, hyperlink: {kind: "external", target: "https://shifted.example.test"}, note: {author: "Shifted", text: "moves with target"}, commentThread: RANGE_MUTATION_THREAD},
      ]},
    ]})).toMatchObject({status: "committed"});
    await s.clearHistory(); s.selectCell(sheetId, source); expect(cut ? s.cutSelection() : s.copySelection()).toMatchObject({status: cut ? "cut" : "copied"});
    s.selectCell(sheetId, target); const before = s.snapshot();
    expect(await s.execute({kind: cut ? "session.insertCutCells" : "session.insertCopiedCells", shift: vertical ? "down" : "right"})).toMatchObject({status: "committed"});
    const after = s.snapshot(), placed = after.workbook.cell(sheetId, target);
    expect(placed).toMatchObject({input: `insert-${seed}`, hyperlink: {target: "https://insert.example.test"}, note: {author: "Insert", text: `seed:${seed}`}});
    if (cut) expect(placed?.commentThread).toEqual(RANGE_MUTATION_THREAD); else expectCopiedCommentThread(placed?.commentThread, RANGE_MUTATION_THREAD);
    expect(after.workbook.cell(sheetId, shiftedTarget)).toMatchObject({input: "shift me", hyperlink: {target: "https://shifted.example.test"}, note: {author: "Shifted", text: "moves with target"}, commentThread: RANGE_MUTATION_THREAD});
    if (cut) expect(after.workbook.cell(sheetId, source)).toBeUndefined();
    else expect(after.workbook.cell(sheetId, source)).toMatchObject({note: {author: "Insert", text: `seed:${seed}`}, commentThread: RANGE_MUTATION_THREAD});
    expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
    expect(after.clipboard).toBe(cut ? null : before.clipboard); expect(after.clipboardOverlayVisible).toBe(false);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
