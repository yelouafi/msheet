import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";

it("preserves original nonblank validation across cell-data and content clearing", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {}), sheetId = "sheet-1";
  const range = (row: number) => ({start: {row, col: 0}, end: {row, col: 0}});
  try {
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
      condition: {kind: "list", source: {kind: "literal", values: ["North"]}}, allowBlank: false, invalidBehavior: "reject",
    }})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId,
      writes: [0, 1, 2].map(row => ({row, col: 0, input: "North"}))})).status).toBe("committed");
    const commands: WorkbookCommand[] = [
      // The old low-level deletion clears cell data, retaining validation.
      // In this unformatted fixture, content/format clearing has that effect.
      {kind: "workbook.batch", commands: [
        {kind: "cells.clearContent", sheetId, ranges: [range(0)]},
        {kind: "cells.clearFormatting", sheetId, ranges: [range(0)]},
      ]},
      {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: ""}]},
      {kind: "cells.clearContent", sheetId, ranges: [range(2)]},
    ];
    const before = runtime.snapshot(), notify = vi.fn(), unsubscribe = runtime.subscribe(notify);
    try {
      for (const [row, command] of commands.entries()) {
        expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "dataValidation",
          validation: [{sheetId, ruleId: "rule-1", behavior: "reject", row, col: 0}]});
        expect(runtime.snapshot()).toBe(before);
        expect(runtime.snapshot().cell(sheetId, {row, col: 0})?.input).toBe("North");
      }
      expect(notify).not.toHaveBeenCalled();
      expect(runtime.snapshot().sheet(sheetId).dataValidationRules).toEqual(before.sheet(sheetId).dataValidationRules);
    } finally {unsubscribe();}
  } finally {runtime.dispose();}
});
