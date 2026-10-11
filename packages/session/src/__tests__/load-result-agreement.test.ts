import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../runtime";

it("threads the host's result agreement to the runtime load; the default stays strict", async () => {
  const source = createWorkbookSession({rows: 20, cols: 5}, error => {throw error;});
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+1"}]});
  const document = structuredClone(source.snapshot().workbook.document());
  source.dispose();
  const cell = document.results.cells["sheet-1"].find(entry => entry.row === 0 && entry.col === 0)!;
  (cell.data as {value: unknown}).value = {kind: "number", value: 99};
  expect(loadWorkbookSession(document, {}, error => {throw error;})).toMatchObject({status: "rejected"});
  const loaded = loadWorkbookSession(document, {resultAgreement: "recompute"}, error => {throw error;});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(loaded.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 2});
  loaded.session.dispose();
});
