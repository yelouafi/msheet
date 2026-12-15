import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result)); return result.commit;
}
function load(document: unknown) {
  const result = loadWorkbookRuntime(document, options, error => {throw error;});
  expect(result.status).toBe("loaded"); if (result.status !== "loaded") throw Error(result.message); return result.runtime;
}
it.each(["native", "xlsx"] as const)("retains the original Orders partial move and metadata through %s and continued editing", async format => {
  const fsModule = "node:fs/promises", {readFile} = await import(fsModule);
  const bytes = new Uint8Array(await readFile(new URL("../../../../docs/fixtures/practical-workflows/operations.xlsx", import.meta.url)));
  const xlsx = new RuntimeWorkbookXlsxAdapter(options), native = new RuntimeMsheetFormatAdapter(options);
  const document = (await xlsx.import(bytes)).document, runtime = load(document);
  const id = document.sheetOrder.find(id => document.sheets[id].name === "Orders")!;
  try {
    await commit(runtime, {kind: "cells.annotate", sheetId: id, writes: [{row: 1, col: 5, note: {author: "Ada", text: "Move intact"},
      hyperlink: {kind: "range", sheetId: id, range: {start: {row: 1, col: 7}, end: {row: 1, col: 7}}}}]});
    await commit(runtime, {kind: "cells.format", sheetId: id, writes: [{row: 1, col: 5, format: {bold: true, displayFormat: "0.00"}}]});
    await commit(runtime, {kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: {row: 1, col: 5}, end: {row: 1, col: 5}}],
      allowBlank: true, invalidBehavior: "reject", condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "literal", value: 0}}}});
    const filters = runtime.snapshot().document().sheets[id].filters;
    await commit(runtime, {kind: "range.move", sourceSheetId: id, targetSheetId: id,
      sourceRange: {start: {row: 1, col: 5}, end: {row: 1, col: 7}}, targetStart: {row: 3, col: 5}});
    const moved = runtime.snapshot().document();
    const adapter = format === "native" ? native : xlsx;
    const saved = await adapter.export(moved), reopened = await adapter.import(saved.bytes);
    if (adapter === native) {expect(saved.diagnostics).toEqual([]); expect(reopened.document).toEqual(moved);}
    const restored = load(reopened.document), restoredId = reopened.document.sheetOrder.find(key => reopened.document.sheets[key].name === "Orders")!;
    try {
      const snapshot = restored.snapshot();
      expect([5, 6, 7].map(col => snapshot.cell(restoredId, {row: 1, col})?.input ?? "")).toEqual(["", "", ""]);
      expect([5, 6, 7].map(col => snapshot.cell(restoredId, {row: 3, col})?.input)).toEqual(["=LET(g,C2*D2,g*(1-E2))", "=F4*Rates!$B$2", "=F4+G4"]);
      expect(snapshot.cell(restoredId, {row: 3, col: 7})?.value).toEqual({kind: "number", value: 10.2});
      expect(snapshot.cell(restoredId, {row: 1, col: 11})?.input).toBe("=SUM(H3:H62)");
      const total = snapshot.cell(restoredId, {row: 1, col: 11})?.value;
      expect(total).toMatchObject({kind: "number"});
      if (typeof total !== "object" || total === null || total.kind !== "number") throw Error("Expected numeric Orders total");
      expect(total.value).toBeCloseTo(3814.89, 8);
      expect(snapshot.cell(restoredId, {row: 3, col: 5})).toMatchObject({format: {bold: true, displayFormat: "0.00"},
        note: {author: "Ada", text: "Move intact"}, hyperlink: {kind: "range", sheetId: restoredId, range: {start: {row: 3, col: 7}, end: {row: 3, col: 7}}}});
      expect(Object.values(snapshot.document().sheets[restoredId].filters ?? {}).map(filter => filter.range)).toEqual(Object.values(filters ?? {}).map(filter => filter.range));
      const validation = snapshot.sheet(restoredId).dataValidationRules;
      expect(validation).toHaveLength(1); expect(validation?.[0].ranges).toEqual([{start: {row: 3, col: 5}, end: {row: 3, col: 5}}]);
      expect(await restored.execute({kind: "cells.write", sheetId: restoredId, writes: [{row: 3, col: 5, input: "-1"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
      await commit(restored, {kind: "cells.write", sheetId: restoredId, writes: [{row: 1, col: 2, input: "2"}]});
      expect(restored.snapshot().cell(restoredId, {row: 3, col: 7})?.value).toEqual({kind: "number", value: 20.4});
    } finally {restored.dispose();}
  } finally {runtime.dispose();}
});
