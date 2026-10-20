import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {readOoxmlArchive} from "@msheet/ooxml";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

it.each([false, true])("reopens live # references with Excel ANCHORARRAY encoding, blocked=%s", async blocked => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, sheetId = "sheet-1";
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 2, input: "2"}, {row: 0, col: 0, input: "=SEQUENCE(C1)"},
      {row: 0, col: 3, input: "=SUM(A1#)"}, {row: 0, col: 4, input: "=ROWS(A1#)"},
      {row: 3, col: 0, input: "=SEQUENCE(2,1,3)"}, {row: 0, col: 10, input: "=SUM(A1#:A4#)"},
      {row: 0, col: 12, input: "=SUM(A1:A2:A4#)"}, {row: 0, col: 11, input: "=SUM(LAMBDA(x,x)(A1)#)"}, {row: 0, col: 6, input: "=FILTER(A1#,A1#>0)*10"}, {row: 0, col: 8, input: "=LET(x,A1,SUM(x#))"},
      ...(blocked ? [{row: 1, col: 0, input: "x"}] : []),
    ]})).status).toBe("committed");
    const adapter = new RuntimeWorkbookXlsxAdapter(options), exported = await adapter.export(runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    const archive = await readOoxmlArchive(exported.bytes), xml = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
    expect(xml).toContain("SUM(_xlfn.ANCHORARRAY(A1))");
    expect(xml).toContain("SUM(A1:A2:_xlfn.ANCHORARRAY(A4))");
    expect(xml).toContain("SUM(_xlfn.ANCHORARRAY(A1):_xlfn.ANCHORARRAY(A4))");
    expect(xml).toContain("_xlfn.ANCHORARRAY(_xlfn.LAMBDA(_xlpm.x,_xlpm.x)(A1))");
    expect(xml).toContain("ROWS(_xlfn.ANCHORARRAY(A1))");
    expect(xml).toContain("_xlfn.LET(_xlpm.x,A1,SUM(_xlfn.ANCHORARRAY(_xlpm.x)))");
    const imported = await adapter.import(exported.bytes); expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual(blocked ? {kind: "error", type: "#SPILL!"} : {kind: "number", value: 3});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.value).toEqual({kind: "number", value: blocked ? 1 : 2});
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: ""}, {row: 0, col: 2, input: "3"}]})).status).toBe("committed");
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 6});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 2, col: 6})?.value).toEqual({kind: "number", value: 30});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 10})?.value).toEqual({kind: "number", value: 13});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 11})?.value).toEqual({kind: "number", value: 6});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 12})?.value).toEqual({kind: "number", value: 13});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("preserves a user named ANCHORARRAY callable and qualified live references", async () => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: "name.setFormula", name: "ANCHORARRAY", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=LAMBDA(x,x+1)"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=ANCHORARRAY(2)"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Spill Source"})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.create", name: "Report"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [
      {row: 0, col: 0, input: "=SUM('Spill Source'!$A$1#)"}, {row: 0, col: 1, input: "=ROWS('Spill Source'!$A$1#)"},
    ]})).status).toBe("committed");
    const adapter = new RuntimeWorkbookXlsxAdapter(options), imported = await adapter.import((await adapter.export(runtime.snapshot().document())).bytes);
    const loaded = loadWorkbookRuntime(imported.document, options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toMatchObject({input: "=ANCHORARRAY(2)", value: {kind: "number", value: 3}});
      expect(loaded.runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 3});
      expect(loaded.runtime.snapshot().cell("sheet-2", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 1});
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=SEQUENCE(3)"}]})).status).toBe("committed");
      expect(loaded.runtime.snapshot().cell("sheet-2", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 6});
      expect(loaded.runtime.snapshot().cell("sheet-2", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 3});
    }
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
