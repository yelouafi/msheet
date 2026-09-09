import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookRemoveDuplicatesReadModel} from "../workbook-remove-duplicates";
const sheetId = "sheet-1";
it("disables cleanup for a follower-only spill selection and permits it after the spill is removed", async () => {
  const session = createWorkbookSession({rows: 20, cols: 5, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: '=IF(SEQUENCE(4),"","")'}]});
    session.select(sheetId, {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 3, col: 0}}]});
    const before = session.snapshot();
    expect(getWorkbookRemoveDuplicatesReadModel(before)).toMatchObject({enabled: false, canApply: false, errorCode: "structuredRange", command: null});
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "plain"}]});
    expect(getWorkbookRemoveDuplicatesReadModel(session.snapshot()).canApply).toBe(true);
    expect(getWorkbookRemoveDuplicatesReadModel(before, {hasHeaders: false, columnIndexes: [0]}).canApply).toBe(false);
  } finally {session.dispose();}
});
it("caps a connected source before expanding it into a column-choice draft", async () => {
  const session = createWorkbookSession({rows: 1100, cols: 110}, () => {});
  try {
    // A connected L shape has only 1,100 stored cells, but a 100,100-cell region.
    await session.execute({kind: "cells.write", sheetId, writes: [
      ...Array.from({length: 1001}, (_, row) => ({row, col: 0, input: "x"})),
      ...Array.from({length: 99}, (_, index) => ({row: 0, col: index + 1, input: "x"})),
    ]});
    session.goTo("A1");
    expect(getWorkbookRemoveDuplicatesReadModel(session.snapshot())).toMatchObject({enabled: false, canApply: false, errorCode: "sourceTooLarge", columns: [], command: null});
  } finally {session.dispose();}
});
it("does not allocate column drafts for an oversized source when another eligibility error takes precedence", async () => {
  const session = createWorkbookSession({rows: 10, cols: 1_000_000_000}, () => {});
  try {
    await session.selectHeader(sheetId, {kind: "all"});
    session.beginEdit();
    const model = getWorkbookRemoveDuplicatesReadModel(session.snapshot());
    expect(model).toMatchObject({enabled: false, errorCode: "editing", columns: [], command: null});
  } finally {session.dispose();}
});
