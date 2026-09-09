import {expect, it, vi} from "vitest";
import * as language from "@msheet/formula-language";
import {createWorkbookRuntime} from "../index";

it("parses repeated unformatted inputs once per large transaction", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  const parse = vi.spyOn(language, "createCellDataFromInput");
  try {
    const result = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 128}, (_, row) => ({row, col: 0, input: "25%"}))});
    expect(result.status).toBe("committed");
    expect(parse).toHaveBeenCalledTimes(1);
    const first = runtime.snapshot().cell("sheet-1", {row: 0, col: 0})!;
    const second = runtime.snapshot().cell("sheet-1", {row: 1, col: 0})!;
    expect(first).not.toBe(second);
    expect(first.source).not.toBe(second.source);
    expect(first.format).not.toBe(second.format);
    expect(first).toMatchObject({input: "25%", source: {kind: "number", isPercent: true}, value: {kind: "number", value: 0.25}});
  } finally {parse.mockRestore(); runtime.dispose();}
});

it("separates text interpretation and formatted destinations and resets the parse cache per preparation", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 2, col: 0, format: {bold: true}}]});
    const parse = vi.spyOn(language, "createCellDataFromInput");
    try {
      const writes = [{row: 0, col: 0, input: "25%"}, {row: 1, col: 0, input: "25%", interpretation: "text" as const}, {row: 2, col: 0, input: "25%"}, {row: 3, col: 0, input: "25%"}];
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
      expect(parse).toHaveBeenCalledTimes(3);
      expect(runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toBe("25%");
      expect(runtime.snapshot().cell("sheet-1", {row: 2, col: 0})?.format?.bold).toBe(true);
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 4, col: 0, input: "25%"}]})).status).toBe("committed");
      expect(parse).toHaveBeenCalledTimes(4);
    } finally {parse.mockRestore();}
  } finally {runtime.dispose();}
});
