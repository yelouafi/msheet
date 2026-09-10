import {expect} from "vitest";
import {SpreadsheetEngine} from "@msheet/workbook";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeWorkbookXlsxAdapter} from "../../runtime";
import {parseXlsxWorkbook, serializeXlsxWorkbook} from "../../index";

/** Compare independently recalculated adapters through the same public XLSX
 * data model. Keep all document fields: metadata loss must fail this comparison. */
export async function expectRuntimeAdapterParity(bytes: Uint8Array) {
  const original = await parseXlsxWorkbook(bytes);
  const legacy = new SpreadsheetEngine({persistence: {load: () => original.document, save: () => {}}});
  const expected = await parseXlsxWorkbook((await serializeXlsxWorkbook(legacy.createWorkbookDocument())).bytes);
  const adapter = new RuntimeWorkbookXlsxAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  const imported = await adapter.import(bytes), before = JSON.stringify(imported.document);
  const exported = await adapter.export(imported.document);
  const actual = await parseXlsxWorkbook(exported.bytes);
  expect(actual.document).toEqual(expected.document);
  expect(JSON.stringify(imported.document)).toBe(before);
}

