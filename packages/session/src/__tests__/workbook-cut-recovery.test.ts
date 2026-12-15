import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookSession, type WorkbookSessionCommand} from "../runtime";

const sheetId = "sheet-1";
const filterMessage = "Worksheet filter moves require source and destination wholly inside the same filter body; headers, totals, boundary crossings and cross-sheet moves are unsupported.";
const formulaMessage = "Cannot safely update a formula range that partially intersects this move or has unproven geometry. Partial references support only non-overlapping same-sheet edge strips whose destination stays inside the remaining reference; other partial, overlapping or unproven ranges are unsupported.";

it.each(["filter", "formula"] as const)("explains the %s move restriction while preserving published state and usable redo", async restriction => {
  const s = createWorkbookSession({rows: 70, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  const execute = async (command: WorkbookSessionCommand) => expect(await s.execute(command)).toMatchObject({status: "committed"});
  try {
    s.goTo("F2"); expect(await s.pasteText("2\t3\t=F2*G2\n4\t5\t=F3*G3")).toMatchObject({status: "committed"});
    await execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 11, input: "=SUM(H2:H62)"}]});
    if (restriction === "filter") await execute({kind: "filter.set", target: {kind: "range", sheetId},
      range: {start: {row: 0, col: 0}, end: {row: 61, col: 7}}, hasHeaders: true, criteria: {}});
    await execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 19, input: "redo marker"}]});
    const redoDocument = s.snapshot().workbook.document();
    await s.undo();
    s.goTo(restriction === "filter" ? "F2:H2" : "F3:H3"); expect(s.cutSelection()).toMatchObject({status: "cut"}); s.goTo(restriction === "filter" ? "F1" : "F5");
    const before = s.snapshot(), document = before.workbook.document(), clipboardDocuments = s.exportClipboardDocuments();
    expect(before.history).toEqual({undoDepth: restriction === "filter" ? 3 : 2, redoDepth: 1});
    expect(clipboardDocuments).toHaveLength(1);
    expect(before.clipboard?.ranges).toEqual([{start: {row: restriction === "filter" ? 1 : 2, col: 5}, end: {row: restriction === "filter" ? 1 : 2, col: 7}}]);
    expect(Object.keys(before.workbook.sheet(sheetId).filters)).toHaveLength(restriction === "filter" ? 1 : 0);
    expect(before.clipboard?.mode).toBe("cut");
    expect(before.workbook.cell(sheetId, {row: 1, col: 11})?.value).toEqual({kind: "number", value: 26});
    expect(await s.pasteClipboard()).toMatchObject({status: "rejected", code: "invalidRangeMove",
      message: restriction === "filter" ? filterMessage : formulaMessage});
    const after = s.snapshot();
    expect(after).toBe(before);
    expect(after.workbook.revision).toBe(before.workbook.revision);
    expect(after.workbook.document()).toEqual(document);
    expect(after.history).toEqual(before.history); expect(after.clipboard).toBe(before.clipboard);
    expect(s.exportClipboardDocuments()).toEqual(clipboardDocuments);
    expect(after.workbook.cell(sheetId, {row: 1, col: 5})?.input).toBe("2");
    expect(after.workbook.cell(sheetId, {row: 1, col: 7})).toMatchObject({input: "=F2*G2", value: {kind: "number", value: 6}});
    expect(after.workbook.cell(sheetId, {row: 3, col: 5})).toBeUndefined();
    expect(after.workbook.cell(sheetId, {row: 1, col: 11})?.value).toEqual({kind: "number", value: 26});
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(redoDocument);
    expect(s.snapshot().workbook.cell(sheetId, {row: 0, col: 19})?.input).toBe("redo marker");
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(document);
  } finally {s.dispose();}
});

it("requires a new cut after an edit and moves the partial range with its filter and exact undo/redo", async () => {
  const s = createWorkbookSession({rows: 70, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  try {
    s.goTo("F2"); expect(await s.pasteText("2\t3\t=F2*G2\n4\t5\t=F3*G3")).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 11, input: "=SUM(H2:H62)"}]})).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "filter.set", target: {kind: "range", sheetId},
      range: {start: {row: 0, col: 0}, end: {row: 61, col: 7}}, criteria: {}})).toMatchObject({status: "committed"});
    s.goTo("F2:H2"); expect(s.cutSelection()).toMatchObject({status: "cut"});
    expect(await s.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 19, input: "edit after cut"}]})).toMatchObject({status: "committed"});
    expect(Object.keys(s.snapshot().workbook.sheet(sheetId).filters)).toHaveLength(1);
    s.goTo("F4"); expect(await s.pasteClipboard()).toMatchObject({status: "rejected", code: "staleCutSource"});
    s.goTo("F2:H2"); expect(s.cutSelection()).toMatchObject({status: "cut"}); s.goTo("F4");
    const before = s.snapshot();
    expect(await s.pasteClipboard()).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.workbook.sheet(sheetId).filters).toEqual(before.workbook.sheet(sheetId).filters);
    expect(after.history).toEqual({undoDepth: 5, redoDepth: 0});
    expect(after.workbook.cell(sheetId, {row: 1, col: 5})).toBeUndefined();
    expect(after.workbook.cell(sheetId, {row: 3, col: 7})).toMatchObject({input: "=F4*G4", value: {kind: "number", value: 6}});
    expect(after.workbook.cell(sheetId, {row: 1, col: 11})).toMatchObject({input: "=SUM(H3:H62)", value: {kind: "number", value: 26}});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
