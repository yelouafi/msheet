import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";

it("strictly reopens native spill-reference dependencies and continues shape/obstruction edits", async () => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, sheetId = "sheet-1";
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 2, input: "2"}, {row: 0, col: 0, input: "=SEQUENCE(C1)"},
      {row: 0, col: 3, input: "=SUM(A1#)"}, {row: 0, col: 4, input: "=ROWS(A1#)"}, {row: 0, col: 6, input: "=FILTER(A1#,A1#>0)*10"},
    ]})).status).toBe("committed");
    const document = runtime.snapshot().document(), adapter = new RuntimeMsheetFormatAdapter(options);
    const imported = await adapter.import((await adapter.export(document)).bytes);
    expect(imported.diagnostics).toEqual([]); expect(imported.document).toEqual(document);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.report.changedCells).toBe(0);
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "3"}]})).status).toBe("committed");
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 6});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 2, col: 6})?.value).toEqual({kind: "number", value: 30});
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "1"}, {row: 2, col: 0, input: "x"}]})).status).toBe("committed");
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "3"}]})).status).toBe("committed");
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toMatchObject({kind: "error", type: "#SPILL!"});
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: ""}]})).status).toBe("committed");
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 6});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
