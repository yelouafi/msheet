import {expect} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeWorkbookXlsxAdapter} from "../../runtime";
import {parseXlsxWorkbook} from "../../index";
import {decodeBase64} from "../../binary-base64";
import type {WorkbookXlsxDiagnostic} from "../../workbook-xlsx-adapter";
import oracle from "./shared-adapter-oracle.json";
import type {ChartSeriesStyle} from "@msheet/core/types";

// Reviewed A2 delta to historical RGB-only exports. Historical fixture bytes stay
// untouched; every other document field and diagnostic remains an exact oracle.
export const expectedOfficePalette = {colors: {lt1: "#ffffff", dk1: "#000000", lt2: "#e7e6e6", dk2: "#44546a", accent1: "#4472c4", accent2: "#ed7d31", accent3: "#a5a5a5", accent4: "#ffc000", accent5: "#5b9bd5", accent6: "#70ad47", hlink: "#0563c1", folHlink: "#954f72"}};
export function expectedThemeExport(document: Awaited<ReturnType<typeof parseXlsxWorkbook>>["document"], linked = false) {
  expect(document.colorTheme).toBeUndefined();
  expect(document.defaultTextColor).toBe("#000000");
  const {defaultTextColor: _default, ...rest} = document;
  return {...rest, colorTheme: expectedOfficePalette, defaultTextColor: linked ? {kind: "theme" as const, slot: "dk1" as const} : "#000000"};
}

// Reviewed chart-only deltas to these exact historical archives. The fixtures
// remain untouched, and every field outside the literal color patches stays in
// the full-document comparison. Do not resolve colors through production code.
const blueFill = {fill: {color: "#4285f4"}}, greenFill = {fill: {color: "#34a853"}};
const blueLine = {line: {color: "#4285f4"}, marker: {fill: {color: "#4285f4"}, line: {color: "#ffffff"}}};
const greenLine = {line: {color: "#34a853"}, marker: {fill: {color: "#34a853"}, line: {color: "#ffffff"}}};
const blueBubble = {fill: {color: "#4285f4"}, line: {color: "#4285f4"}};
const greenBubble = {fill: {color: "#34a853"}, line: {color: "#34a853"}};
// Imported category styles key each data point by its category line: [row, first column, last column].
type ChartColorDelta = {before: (ChartSeriesStyle | undefined)[]; after: ChartSeriesStyle[]; categories?: (ChartSeriesStyle & {line: [number, number, number]})[]};
const pieCategories: ChartColorDelta["categories"] = [{...blueFill, line: [1, 0, 1]}, {...greenFill, line: [2, 0, 1]}];
const chartColorDeltas: Record<string, ChartColorDelta> = {
  "spreadsheetml-pivot-tables.test:274": {before: [undefined], after: [blueFill]},
  "xlsx-codec.test:1296": {before: [undefined, undefined], after: [blueLine, greenLine]},
  "xlsx-codec.test:1383": {before: [undefined], after: [blueLine]},
  "xlsx-codec.test:1488": {before: [undefined], after: [blueBubble]},
  "xlsx-codec.test:1640": {before: [{fill: {color: "#123456"}}], after: [{fill: {color: "#123456"}, line: {color: "#123456"}}]},
  "xlsx-codec.test:1709": {before: [undefined], after: [blueBubble]},
  "xlsx-codec.test:1791": {before: [undefined], after: [greenBubble]},
  "xlsx-codec.test:1872": {before: [undefined, undefined], after: [blueBubble, greenBubble]},
  "xlsx-codec.test:2000": {before: [undefined], after: [blueBubble]},
  "xlsx-codec.test:2103": {before: [undefined], after: [blueBubble]},
  "xlsx-codec.test:2319": {before: [undefined], after: [{fill: {color: "#34a853", transparency: 0.25}, line: {color: "#34a853"}}]},
  "xlsx-codec.test:2397": {before: [undefined], after: [greenBubble]},
  "xlsx-codec.test:2477": {before: [undefined], after: [blueLine]},
  "xlsx-codec.test:2554": {before: [undefined, {line: {color: "#7c3aed", dash: "dash", width: 2}, marker: {shape: "circle", size: 8}}],
    after: [blueFill, {line: {color: "#7c3aed", dash: "dash", width: 2}, marker: {shape: "circle", size: 8, fill: {color: "#7c3aed"}, line: {color: "#ffffff"}}}]},
  "xlsx-codec.test:2622": {before: [undefined], after: [blueLine]},
  "xlsx-codec.test:2636": {before: [undefined], after: [blueLine]},
  "xlsx-codec.test:2668": {before: [undefined, undefined], after: [blueFill, greenFill], categories: [{...blueFill, line: [1, 0, 2]}, {...greenFill, line: [2, 0, 2]}]},
  "xlsx-codec.test:2701": {before: [undefined], after: [blueFill], categories: pieCategories},
  "xlsx-codec.test:2768": {before: [undefined], after: [blueFill], categories: pieCategories},
  "loss:explicit Bubble labels": {before: [undefined], after: [blueBubble]},
  "loss:extra Pie series": {before: [undefined], after: [blueFill], categories: pieCategories},
};
export function expectedChartColorExport(document: Awaited<ReturnType<typeof parseXlsxWorkbook>>["document"], referenceId: string) {
  const delta = chartColorDeltas[referenceId];
  if (!delta) return document;
  const charts = Object.values(document.sheetObjects ?? {}).filter(object => object.kind === "chart");
  expect(charts).toHaveLength(1);
  const object = charts[0], chart = object.chart!;
  expect(chart.series?.map(item => item.style)).toEqual(delta.before);
  if (delta.categories) expect(chart.categoryStyles).toBeUndefined();
  return {...document, sheetObjects: {...document.sheetObjects, [object.id]: {...object, chart: {...chart,
    series: chart.series!.map((item, index) => ({...item, style: delta.after[index]})),
    ...(delta.categories ? {categoryStyles: delta.categories.map(({line: [row, start, end], ...style}) => ({...style,
      sourceLine: {sheetId: object.sheetId, range: {start: {row, col: start}, end: {row, col: end}}}}))} : {}),
  }}}};
}

// TD-a: this generated grouping input authored four typed dates. Historical
// custom m/d/yyyy styles in input/output now use the Date preset code; every other field stays
// in the complete independent oracle comparison. Do not regenerate archive hashes.
function expectedRegionalDateExport(document: Awaited<ReturnType<typeof parseXlsxWorkbook>>["document"], referenceId: string) {
  if (referenceId !== "spreadsheetml-pivot-tables.test:788") return document;
  const sheet = document.sheets["sheet-1"];
  const keys = ["1,1", "2,1", "3,1", "4,1"];
  expect(keys.map(key => sheet.cells[key]?.format?.displayFormat)).toEqual(["m/d/yyyy", "m/d/yyyy", "m/d/yyyy", "m/d/yyyy"]);
  const cells = {...sheet.cells};
  for (const key of keys) cells[key] = {...cells[key], format: {...cells[key].format, displayFormat: "m/d/yy"}};
  return {...document, sheets: {...document.sheets, "sheet-1": {...sheet, cells}}};
}

// SNAPFILTER-S1a: these archives contain stale hidden flags. Import retains the
// flags as stored rather than applying the criteria to recalculated values.
function expectedSnapshotExport(document: Awaited<ReturnType<typeof parseXlsxWorkbook>>["document"], referenceId: string) {
  if (referenceId !== "xlsx-codec.test:365" && referenceId !== "xlsx-codec.test:442") return document;
  const id = document.sheetOrder[0], sheet = document.sheets[id];
  expect(sheet.filteredRows).toEqual({1: true, 2: true, 3: true});
  if (referenceId === "xlsx-codec.test:442") {
    // S2 pass 2: the historical red color criterion has no directly matching E cell.
    // Export omits it, so the new archive no longer carries its import-only loss.
    expect(sheet.filterLoss?.lossyColumns).toEqual(new Set([4]));
    return {...document, sheets: {...document.sheets, [id]: {...sheet,
      filterLoss: {lossyColumns: new Set(), descriptions: []}, filteredRows: {2: true}}}};
  }
  expect(sheet.cells["3,2"].value).toEqual({kind: "number", value: 0});
  // S2: this historical output still carries an unmatched Tea criterion in E.
  // The new export drops it, so its import-only loss set is now empty.
  expect(sheet.filterLoss?.lossyColumns).toEqual(new Set([4]));
  return {...document, sheets: {...document.sheets, [id]: {...sheet,
    filterLoss: {lossyColumns: new Set(), descriptions: []}, filteredRows: {}, cells: {...sheet.cells,
    "3,2": {...sheet.cells["3,2"], value: {kind: "number" as const, value: 18}},
  }}}};
}

/** Compare against independently recalculated historical exports. Match the
 * complete decoded input so new inputs cannot silently reuse an unrelated
 * oracle. Keep all output document fields: metadata loss must fail. */
export async function expectRuntimeAdapterParity(referenceId: string, bytes: Uint8Array, additionalExportDiagnostics: readonly WorkbookXlsxDiagnostic[] = [], linkedDefault = false) {
  const originalBytes = bytes.slice();
  const original = await parseXlsxWorkbook(bytes);
  const candidates = oracle.filter(record => record.referenceId === referenceId);
  expect(candidates.length, `Missing captured oracle ${referenceId}`).toBeGreaterThan(0);
  let reference: typeof oracle[number] | undefined;
  for (const candidate of candidates) {
    const capturedInput = await parseXlsxWorkbook(decodeBase64(candidate.input)!);
    const themedInput = expectedThemeExport(capturedInput.document, linkedDefault);
    // This one input is an external multi-series Pie archive, not our export.
    const expectedInput = expectedRegionalDateExport(referenceId === "xlsx-codec.test:2768" ? themedInput : expectedChartColorExport(themedInput, referenceId), referenceId);
    const canonical = (value: unknown) => JSON.stringify(value, (_key, item) => item && typeof item === "object" && !Array.isArray(item)
      ? Object.fromEntries(Object.entries(item).sort(([a], [b]) => a.localeCompare(b))) : item);
    if (canonical(expectedInput) !== canonical(original.document)) continue;
    expect(original.document).toEqual(expectedInput);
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
  expect(imported.diagnostics).toEqual([...original.warnings.map(warning => ({severity: "warning", ...warning})),
    ...(referenceId === "xlsx-codec.test:365" ? [{severity: "warning", code: "tables-and-filters", sheetName: "Sheet1",
      message: "Filter on Sheet1!E1:F4 uses criteria msheet cannot represent (column E: values that match no cell (e.g. formatted numbers such as 1,234)). Rows Excel hid stay hidden, but msheet will not re-evaluate those criteria. Changing or removing this filter unhides them."}] : []),
    ...(referenceId === "xlsx-codec.test:442" ? [{severity: "warning", code: "tables-and-filters", sheetName: "Sheet1",
      message: "Filter on Sheet1!A1:F4 uses criteria msheet cannot represent (column E: colors that match no cell's own format). Rows Excel hid stay hidden, but msheet will not re-evaluate those criteria. Reapplying, changing or removing this filter unhides them; only the remaining criteria are then evaluated."}] : []),
  ]);
  expect(exported.diagnostics).toEqual([...additionalExportDiagnostics, ...reference.warnings.map(warning => ({severity: "warning", ...warning}))]);
  const actual = await parseXlsxWorkbook(exported.bytes);
  expect(actual.warnings).toEqual(expected.warnings);
  expect(actual.document).toEqual(expectedSnapshotExport(expectedRegionalDateExport(expectedChartColorExport(expectedThemeExport(expected.document, linkedDefault), referenceId), referenceId), referenceId));
  expect(bytes).toEqual(originalBytes);
  expect(JSON.stringify(imported.document)).toBe(before);
}
