import {expect} from "vitest";
import {SpreadsheetEngine} from "@msheet/workbook";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeWorkbookXlsxAdapter} from "../../runtime";
import {parseXlsxWorkbook, serializeXlsxWorkbook} from "../../index";
import type {WorkbookXlsxDiagnostic} from "../../workbook-xlsx-adapter";

/** Compare independently recalculated adapters through the same public XLSX
 * data model. Keep all document fields: metadata loss must fail this comparison. */
export async function expectRuntimeAdapterParity(bytes: Uint8Array, additionalExportDiagnostics: readonly WorkbookXlsxDiagnostic[] = []) {
  const originalBytes = bytes.slice();
  const original = await parseXlsxWorkbook(bytes);
  const legacy = new SpreadsheetEngine({persistence: {load: () => original.document, save: () => {}}});
  const legacyExport = await serializeXlsxWorkbook(legacy.createWorkbookDocument());
  const expected = await parseXlsxWorkbook(legacyExport.bytes);
  const adapter = new RuntimeWorkbookXlsxAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  const imported = await adapter.import(bytes), before = JSON.stringify(imported.document);
  const exported = await adapter.export(imported.document);
  expect(imported.diagnostics).toEqual(original.warnings.map(warning => ({severity: "warning", ...warning})));
  expect(exported.diagnostics).toEqual([...additionalExportDiagnostics, ...legacyExport.warnings.map(warning => ({severity: "warning", ...warning}))]);
  const actual = await parseXlsxWorkbook(exported.bytes);
  expect(actual.warnings).toEqual(expected.warnings);
  expect(actual.document).toEqual(expected.document);
  expect(bytes).toEqual(originalBytes);
  expect(JSON.stringify(imported.document)).toBe(before);
}
