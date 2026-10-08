import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookDocument} from "@msheet/workbook-runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {readXlsx} from "@msheet/xlsx";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

const message = "Custom workbook locale, formula language, input separators, date-entry order, currency preference and workbook name are not preserved in XLSX. Cell values, formulas and explicit cell formats are exported separately.";
const warning = {severity: "warning", code: "unsupported-content", message};
const settings: Partial<WorkbookDocument["settings"]>[] = [
  {locale: "fr-FR"}, {functionLanguage: "fr"}, {dateOrderPreference: "dmy"},
  {decimalSeparator: ","}, {thousandsSeparator: " "}, {currencySymbol: "€"}, {workbookName: "Budget"},
];
it.each(settings)("reports omitted workbook preferences %j without mutating the source", async settings => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    const defaults = runtime.snapshot().document().settings;
    expect((await runtime.execute({kind: "workbook.setSettings", settings})).status).toBe("committed");
    const before = runtime.snapshot().document(), adapter = new RuntimeWorkbookXlsxAdapter({});
    const exported = await adapter.export(before);
    expect(exported.diagnostics).toEqual([warning]);
    const imported = await adapter.import(exported.bytes);
    expect(imported.document.settings).toEqual(defaults);
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});
it("does not report a preference loss for default settings", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {expect((await new RuntimeWorkbookXlsxAdapter({}).export(runtime.snapshot().document())).diagnostics).toEqual([]);}
  finally {runtime.dispose();}
});
it("preserves values, canonical formulas and explicit formats when French preferences reset", async () => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, runtime = createWorkbookRuntime(options, () => {});
  try {
    const defaults = runtime.snapshot().document().settings;
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "1.5"}, {row: 1, col: 0, input: "=SUM(A1,2)"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [0, 1].map(row => ({row, col: 0, format: {displayFormat: '0.00" €"'}}))})).status).toBe("committed");
    expect((await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", dateOrderPreference: "dmy", decimalSeparator: ",", thousandsSeparator: " ", currencySymbol: "€", workbookName: "Budget"}})).status).toBe("committed");
    expect(runtime.snapshot().cellEditorInput("sheet-1", {row: 1, col: 0})).toBe("=SOMME(A1;2)");
    const before = runtime.snapshot().document(), adapter = new RuntimeWorkbookXlsxAdapter(options), exported = await adapter.export(before);
    expect(exported.diagnostics).toEqual([warning]);
    const decoded = await readXlsx(exported.bytes);
    expect(decoded.workbook.sheets[0].cells.find(cell => cell.row === 1)?.formula).toMatchObject({expression: "SUM(A1,2)"});
    const imported = await adapter.import(exported.bytes), loaded = loadWorkbookRuntime(imported.document, options, () => {});
    expect(imported.document.settings).toEqual(defaults);
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      for (const [row, value] of [[0, 1.5], [1, 3.5]]) expect(loaded.runtime.snapshot().cell("sheet-1", {row, col: 0})).toMatchObject({value: {kind: "number", value}, format: {displayFormat: '0.00" €"'}});
      expect(loaded.runtime.snapshot().cellEditorInput("sheet-1", {row: 1, col: 0})).toBe("=SUM(A1,2)");
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});
