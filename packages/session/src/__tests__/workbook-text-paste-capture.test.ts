import {expect, it} from "vitest";
import {ownData} from "@msheet/core/owned-data";
import {createWorkbookSession} from "../workbook-session";
import {prepareWorkbookTextPaste} from "../workbook-text-paste";

it("captures quoted and ragged transport fields in order without retaining the caller target", () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    const start = {row: 2, col: 3};
    const prepared = prepareWorkbookTextPaste(session.snapshot().workbook, "sheet-1", start,
      '"first\tfield"\t""\t"a""b"\n"second\nline"\n=1+2\tlast');
    start.row = 8; start.col = 9;
    expect(prepared.status).toBe("prepared");
    if (prepared.status !== "prepared" || prepared.command.kind !== "cells.editMany") throw new Error("Expected direct edit");
    expect(prepared.command.writes).toEqual([
      {row: 2, col: 3, input: "first\tfield"}, {row: 2, col: 4, input: ""}, {row: 2, col: 5, input: 'a"b'},
      {row: 3, col: 3, input: "second\nline"},
      {row: 4, col: 3, input: "=1+2"}, {row: 4, col: 4, input: "last"},
    ]);
    expect(prepared.target.selection).toEqual({activeCell: {row: 2, col: 3}, ranges: [{start: {row: 2, col: 3}, end: {row: 4, col: 5}}]});
    expect(ownData(prepared)).toBe(prepared);
    expect(ownData(prepared.command.writes)).toBe(prepared.command.writes);
    expect(Object.isFrozen(prepared.command.writes)).toBe(true);
    for (const write of prepared.command.writes) expect(Reflect.set(write, "input", "mutated")).toBe(false);
    expect(session.snapshot().history.undoDepth).toBe(0);
  } finally {session.dispose();}
});
