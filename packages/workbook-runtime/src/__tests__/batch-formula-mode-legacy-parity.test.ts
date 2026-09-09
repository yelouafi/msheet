import {expect, it, vi} from "vitest";
import * as language from "@msheet/formula-language";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";

it("keeps user and canonical formula parsing in separate cache lanes", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  const parse = vi.spyOn(language, "createCellDataFromInput");
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 64}, (_, row) => ({row, col: 0, input: "=1+2", formulaMode: row % 2 === 0 ? "user" as const : "canonical" as const}))})).status).toBe("committed");
    expect(parse).toHaveBeenCalledTimes(2);
    for (const row of [0, 1]) expect(runtime.snapshot().cell("sheet-1", {row, col: 0})?.value).toEqual({kind: "number", value: 3});
  } finally {parse.mockRestore(); runtime.dispose();}
});

it("normalizes user decimals independently of canonical formulas and rejects invalid modes atomically", async () => {
  const runtime = createWorkbookRuntime({settings: {locale: "fr-FR", decimalSeparator: ","}}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=1,5+2", formulaMode: "user"},
      {row: 1, col: 0, input: "=1.5+2", formulaMode: "canonical"},
    ]})).status).toBe("committed");
    for (const row of [0, 1]) expect(runtime.snapshot().cell("sheet-1", {row, col: 0})).toMatchObject({input: "=1.5+2", value: {kind: "number", value: 3.5}});
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "changed"}, {row: 1, col: 0, input: "=1+2", formulaMode: "invalid"},
    ]} as unknown as WorkbookCommand)).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
