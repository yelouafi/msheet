import {expect, it} from "vitest";
import {SpreadsheetEngine, createPivotRangeSource} from "@msheet/workbook";
import {createWorkbookRuntime, importWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {readMsheet, writeMsheet} from "../msheet-adapter";
import {mapLegacyNativeWorkbook} from "../legacy-native-workbook";
import {mapLegacyNativePivots} from "../legacy-native-pivots";

function fixture() {
  const engine = new SpreadsheetEngine({rows: 20, cols: 12, persistence: null}), id = engine.getState().sheetOrder[0];
  engine.setCellInput(id, 0, 0, "Amount"); engine.setCellInput(id, 1, 0, "10");
  engine.addPivotSource(createPivotRangeSource({id: "source", sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}));
  expect(engine.createPivotTable({name: "Report", sourceId: "source", sheetId: id, anchor: {row: 0, col: 5},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}]}}).ok).toBe(true);
  engine.setCellInput(id, 1, 0, "99");
  return readMsheet(writeMsheet(engine.createWorkbookDocument()));
}
it("maps a real legacy Pivot definition and rebuilds it into a verified native document", () => {
  const legacy = fixture(), base = createWorkbookRuntime({}, () => {}).snapshot().document();
  const mapped = mapLegacyNativeWorkbook(legacy, base, 100), pivots = mapLegacyNativePivots(mapped.legacyPivotSources, mapped.legacyPivotTables);
  const imported = importWorkbookRuntime({authored: {...mapped.document, pivotSources: pivots.pivotSources, pivotTables: pivots.pivotTables},
    retainedPivots: pivots.retainedPivots, rebuildPivots: pivots.rebuildPivots, evaluation: {time: 1000, randomSeed: 42}}, {}, () => {});
  if (imported.status !== "loaded") throw new Error(imported.message);
  const document = imported.runtime.snapshot().document();
  expect(Object.keys(document.pivotTables)).toEqual(Object.keys(legacy.pivotTables!));
  expect(document.pivotSources.source.refreshPolicy).toBe("manual");
  expect(Object.values(document.pivotTables)[0].name).toBe("Report");
  expect(Object.keys(document.results.pivots)).toEqual(pivots.rebuildPivots);
  expect(document.results.pivots[pivots.rebuildPivots[0]].sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 99});
  expect(loadWorkbookRuntime(document, {}, () => {}).status).toBe("loaded");
});
it("rejects missing sources, unsupported definitions and unexpected owner data", () => {
  const legacy = fixture(), table = Object.values(legacy.pivotTables!)[0];
  expect(() => mapLegacyNativePivots({}, legacy.pivotTables)).toThrow("Missing");
  expect(() => mapLegacyNativePivots(legacy.pivotSources, {[table.id]: {...table, definition: {...table.definition, schemaVersion: 5}}})).toThrow("version");
  expect(() => mapLegacyNativePivots(legacy.pivotSources, {[table.id]: {...table, retainedResult: {}}})).toThrow("owner");
  const sources = JSON.parse(JSON.stringify(legacy.pivotSources)); delete sources.source.refreshPolicy;
  const mapped = mapLegacyNativePivots(sources, legacy.pivotTables); expect(mapped.pivotSources.source).toMatchObject({refreshPolicy: "manual"});
});
