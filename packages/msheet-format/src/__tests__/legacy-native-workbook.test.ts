import {expect, it} from "vitest";
import {SpreadsheetEngine, createPivotRangeSource} from "@msheet/workbook";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, importWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {readMsheet, writeMsheet} from "../msheet-adapter";
import {mapLegacyNativeWorkbook} from "../legacy-native-workbook";
const base = () => createWorkbookRuntime({rows: 20, cols: 10}, () => {}).snapshot().document();
it("composes legacy sheets, order, names, tables and settings into a loadable literal workbook", () => {
  const engine = new SpreadsheetEngine({rows: 20, cols: 10, persistence: null, locale: "fr-FR", currencySymbol: "€"});
  const first = engine.getState().sheetOrder[0], second = engine.addSheet();
  engine.setCellInput(first, 0, 0, "Name"); engine.setCellInput(first, 1, 0, "Résumé");
  engine.setCellInput(second, 0, 0, "42");
  engine.createTableFromRange(first, {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 0}});
  engine.defineNamedRange("Answer", {sheetId: second, start: {row: 0, col: 0}, end: {row: 0, col: 0}});
  engine.rememberCustomColor("#123456");
  const legacy = readMsheet(writeMsheet(engine.createWorkbookDocument())), fallback = base();
  const mapped = mapLegacyNativeWorkbook(legacy, fallback, 100);
  expect(mapped.formulas).toEqual([]); expect(mapped.document.sheetOrder).toEqual(legacy.sheetOrder);
  const loaded = loadWorkbookRuntime({...mapped.document, pivotSources: {}, pivotTables: {}, results: {...fallback.results,
    cells: mapped.cachedCells, filteredRows: mapped.filteredRows, formulaEvaluations: Object.fromEntries(legacy.sheetOrder.map(id => [id, []]))}}, {}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(loaded.runtime.snapshot().cell(second, {row: 0, col: 0})?.input).toBe("42");
  const document = loaded.runtime.snapshot().document();
  expect(document.settings).toMatchObject({locale: "fr-FR", currencySymbol: "€"});
  expect(document.customColors).toEqual(["#123456"]); expect(Object.keys(document.tables)).toHaveLength(1);
  expect(Object.values(document.namedRanges)[0].name).toBe("Answer");
});
it("retains pending formula and Pivot migration inputs instead of inventing retained results", () => {
  const engine = new SpreadsheetEngine({persistence: null}), id = engine.getState().sheetOrder[0]; engine.setCellInput(id, 0, 0, "=RAND()");
  const legacy = readMsheet(writeMsheet(engine.createWorkbookDocument()));
  const pivotSources = {source: {retained: ["old"]}}, pivotTables = {pivot: {retained: ["result"]}};
  const mapped = mapLegacyNativeWorkbook({...legacy, pivotSources, pivotTables}, base(), 100);
  expect(mapped.formulas).toEqual([{sheetId: id, row: 0, col: 0, formula: "=RAND()"}]);
  expect(mapped.legacyPivotSources).toEqual(pivotSources); expect(mapped.legacyPivotTables).toEqual(pivotTables);
  pivotSources.source.retained[0] = "new"; expect(mapped.legacyPivotSources.source).toEqual({retained: ["old"]});
  expect(mapped.document).not.toHaveProperty("results");
});
it("rejects unknown owners, mismatched identities/orders and a workbook-wide cell overflow", () => {
  const engine = new SpreadsheetEngine({persistence: null}), first = engine.getState().sheetOrder[0], second = engine.addSheet();
  engine.setCellInput(first, 0, 0, "A"); engine.setCellInput(second, 0, 0, "B");
  const legacy = readMsheet(writeMsheet(engine.createWorkbookDocument()));
  for (const input of [{...legacy, unknownOwner: {}}, {...legacy, sheetOrder: [first, first]}, {...legacy, sheets: {...legacy.sheets, [first]: {...legacy.sheets[first], id: "wrong"}}}])
    expect(() => mapLegacyNativeWorkbook(input, base(), 100)).toThrow();
  expect(() => mapLegacyNativeWorkbook(legacy, base(), 1)).toThrow("cell limit");
});

it("calculates mapped legacy formulas through the public import factory without trusting old caches", () => {
  const engine = new SpreadsheetEngine({persistence: null}), id = engine.getState().sheetOrder[0];
  engine.setCellInput(id, 0, 0, "42"); engine.setCellInput(id, 1, 0, "=SUM(A1,1)"); engine.setCellInput(id, 2, 0, "=RAND()");
  const legacy = readMsheet(writeMsheet(engine.createWorkbookDocument())), mapped = mapLegacyNativeWorkbook(legacy, base(), 100);
  const imported = importWorkbookRuntime({authored: {...mapped.document, pivotSources: {}, pivotTables: {}}, retainedPivots: {}, evaluation: {time: 1000, randomSeed: 42}},
    {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  if (imported.status !== "loaded") throw new Error(imported.message);
  expect(imported.runtime.snapshot().cell(id, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 43});
  expect(imported.runtime.snapshot().document().results.formulaEvaluations[id].find(cell => cell.row === 2)?.data).toEqual({time: 1000, randomSeed: 42});
  expect(loadWorkbookRuntime(imported.runtime.snapshot().document(), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {}).status).toBe("loaded");
});

it("records that legacy native Pivot persistence contains definitions but no retained captures", () => {
  const engine = new SpreadsheetEngine({rows: 20, cols: 12, persistence: null}), id = engine.getState().sheetOrder[0];
  engine.setCellInput(id, 0, 0, "Amount"); engine.setCellInput(id, 1, 0, "10");
  engine.addPivotSource(createPivotRangeSource({id: "source", sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}));
  const pivot = engine.createPivotTable({name: "Report", sourceId: "source", sheetId: id, anchor: {row: 0, col: 5},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}]}});
  expect(pivot.ok).toBe(true); engine.setCellInput(id, 1, 0, "99");
  const document = readMsheet(writeMsheet(engine.createWorkbookDocument()));
  const saved = Object.values(document.pivotTables!)[0];
  expect(Object.keys(saved).sort()).toEqual(["anchor", "definition", "id", "name", "resultRevision", "sheetId", "sourceId"]);
  expect(saved.definition.schemaVersion).toBe(6); expect(saved).not.toHaveProperty("sourceSnapshot");
  expect(document).not.toHaveProperty("results");
});
