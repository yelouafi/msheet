import {expect} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeWorkbookXlsxAdapter} from "../../runtime";
import {parseXlsxWorkbook} from "../../index";
import {decodeBase64} from "../../binary-base64";
import type {WorkbookXlsxDiagnostic} from "../../workbook-xlsx-adapter";
import oracle from "./shared-adapter-oracle.json";

/** Compare against independently recalculated historical exports. Match the
 * complete decoded input so new inputs cannot silently reuse an unrelated
 * oracle. Keep all output document fields: metadata loss must fail. */
export async function expectRuntimeAdapterParity(referenceId: string, bytes: Uint8Array, additionalExportDiagnostics: readonly WorkbookXlsxDiagnostic[] = []) {
  const originalBytes = bytes.slice();
  const original = await parseXlsxWorkbook(bytes);
  const candidates = oracle.filter(record => record.referenceId === referenceId);
  expect(candidates.length, `Missing captured oracle ${referenceId}`).toBeGreaterThan(0);
  let reference: typeof oracle[number] | undefined;
  for (const candidate of candidates) {
    const capturedInput = await parseXlsxWorkbook(decodeBase64(candidate.input)!);
    if (JSON.stringify(capturedInput.document) !== JSON.stringify(original.document)) continue;
    expect(original.document).toEqual(capturedInput.document);
    expect(original.warnings).toEqual(capturedInput.warnings);
    expect(additionalExportDiagnostics).toEqual(candidate.additionalExportDiagnostics);
    reference = candidate;
    break;
  }
  expect(reference, `Input changed for ${referenceId}; review its independent expected result`).toBeDefined();
  if (!reference) throw Error(`No matching captured input for ${referenceId}`);
  const expected = await parseXlsxWorkbook(decodeBase64(reference.output)!);
  const adapter = new RuntimeWorkbookXlsxAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  const imported = await adapter.import(bytes), before = JSON.stringify(imported.document);
  const exported = await adapter.export(imported.document);
  expect(imported.diagnostics).toEqual(original.warnings.map(warning => ({severity: "warning", ...warning})));
  expect(exported.diagnostics).toEqual([...additionalExportDiagnostics, ...reference.warnings.map(warning => ({severity: "warning", ...warning}))]);
  const actual = await parseXlsxWorkbook(exported.bytes);
  expect(actual.warnings).toEqual(expected.warnings);
  expect(actual.document).toEqual(expected.document);
  expect(bytes).toEqual(originalBytes);
  expect(JSON.stringify(imported.document)).toBe(before);
}
