import {readNativeTestFile} from "./helpers/native-test-file";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter, type RuntimeWorkbookDocument} from "../runtime-msheet-adapter";
import {createRichEncodingWorkbook, RICH_ENCODING_OPTIONS} from "./helpers/rich-encoding-workbook";

beforeEach(() => vi.stubEnv("TZ", "UTC"));
afterEach(() => vi.unstubAllEnvs());

function normalizeSemantics(document: RuntimeWorkbookDocument) {
  const {time, randomSeed} = document.results.evaluation;
  return {...document, results: {...document.results, evaluation: {time, randomSeed}}};
}

it("builds the rich encoding oracle from commands with literal inputs, metadata, gaps, spills, separate volatile commands and a manual Pivot", async () => {
  const runtime = await createRichEncodingWorkbook();
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document(), sheetId = "sheet-1";
    expect(document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
    expect(document.sheets[sheetId].cells).toHaveLength(13);
    expect(document.sheets["sheet-2"].cells).toEqual([]);
    expect(document.results.cells[sheetId]).toHaveLength(16);
    expect(document.results.cells["sheet-2"]).toEqual([]);
    expect([[0, 0], [0, 2], [1, 0], [1, 1], [1, 2]].map(([row, col]) => {
      const cell = snapshot.cell(sheetId, {row, col});
      return {input: cell?.input, value: cell?.value};
    })).toEqual([
      // Ordinary numeric entry canonicalizes 007 to 7 before persistence.
      {input: "1.50", value: {kind: "number", value: 1.5}}, {input: "7", value: {kind: "number", value: 7}},
      {input: "50%", value: {kind: "number", value: 0.5}}, {input: "TRUE", value: true}, {input: "'123", value: "123"},
    ]);
    expect(snapshot.cell(sheetId, {row: 0, col: 1})).toBeUndefined();
    expect(snapshot.cell(sheetId, {row: 0, col: 0})?.format).toEqual({bold: true, displayFormat: "0.00"});
    expect(snapshot.cell(sheetId, {row: 0, col: 2})?.hyperlink).toEqual({kind: "external", target: "https://example.com/oracle", display: "Oracle"});
    expect(snapshot.cell(sheetId, {row: 0, col: 2})?.note).toEqual({author: "Ada", text: "Retain this note"});
    expect(document.results.cells[sheetId].filter(cell => cell.data.spill)).toEqual([
      {row: 0, col: 4, data: {value: {kind: "number", value: 1}, spill: {kind: "anchor", height: 2, width: 2}}},
      {row: 0, col: 5, data: {value: {kind: "number", value: 2}, spill: {kind: "child", anchor: {row: 0, col: 4}}}},
      {row: 1, col: 4, data: {value: {kind: "number", value: 3}, spill: {kind: "child", anchor: {row: 0, col: 4}}}},
      {row: 1, col: 5, data: {value: {kind: "number", value: 4}, spill: {kind: "child", anchor: {row: 0, col: 4}}}},
    ]);
    expect(document.results.formulaEvaluations[sheetId]).toHaveLength(5);
    expect(document.results.formulaEvaluations["sheet-2"]).toEqual([]);
    expect(document.results.formulaEvaluations[sheetId].filter(cell => cell.row === 8)).toEqual([
      // Writing NOW also recalculates the previously written volatile RAND.
      {row: 8, col: 0, data: {time: 1735776000000, randomSeed: 3221225472}},
      {row: 8, col: 1, data: {time: 1735776000000, randomSeed: 3221225472}},
    ]);
    expect([snapshot.cell(sheetId, {row: 8, col: 0})?.input, snapshot.cell(sheetId, {row: 8, col: 1})?.input]).toEqual(["=RAND()", "=NOW()"]);
    expect(document.results.evaluation).toEqual({time: 1735862400000, randomSeed: 2147483648, calculationSemantics: 2});
    // Seed 3221225472 hashes owner ["cell","sheet-1",8,0] to 1318458957;
    // the first seeded draw is 2524722925 / 2^32 (independently derived with uint32 arithmetic).
    expect(snapshot.cell(sheetId, {row: 8, col: 0})?.value).toEqual({kind: "number", value: 0.5878328636754304});
    expect(snapshot.cell(sheetId, {row: 8, col: 1})?.value).toEqual({kind: "number", value: 45659});
    expect(Object.keys(document.pivotTables)).toEqual(["pivot-1"]);
    expect(Object.keys(document.pivotSources)).toEqual(["pivot-source-1"]);
    expect(document.pivotSources["pivot-source-1"].refreshPolicy).toBe("manual");
    expect(Object.keys(document.results.pivots)).toEqual(["pivot-1"]);
    expect(document.results.pivots["pivot-1"].sourceSnapshot.records).toEqual([{amount: {kind: "number", value: 3}}, {amount: {kind: "number", value: 7}}]);
    expect(snapshot.cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 10});
    expect(snapshot.cell(sheetId, {row: 5, col: 0})?.value).toEqual({kind: "number", value: 30});
    expect([snapshot.cell(sheetId, {row: 3, col: 0})?.value, snapshot.cell(sheetId, {row: 3, col: 1})?.value]).toEqual([
      {kind: "error", type: "#CALC!"}, {kind: "error", type: "#DIV/0!"},
    ]);
  } finally {runtime.dispose();}
});

it("exports the loaded rich v3 oracle unchanged after normalizing workbook calculation semantics", async () => {
  const runtime = await createRichEncodingWorkbook();
  try {
    const document = runtime.snapshot().document(), adapter = new RuntimeMsheetFormatAdapter({...RICH_ENCODING_OPTIONS, resultAgreement: "strict"});
    const exported = await adapter.export(document);
    expect(exported.diagnostics).toEqual([]);
    expect(JSON.parse(await readNativeTestFile(exported.bytes)).version).toBe(3);
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    expect(normalizeSemantics(imported.document)).toEqual(normalizeSemantics(document));
    const loaded = loadWorkbookRuntime(imported.document, {...RICH_ENCODING_OPTIONS, resultAgreement: "strict"}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      expect(normalizeSemantics(loaded.runtime.snapshot().document())).toEqual(normalizeSemantics(document));
      expect(JSON.parse(await readNativeTestFile((await adapter.export(loaded.runtime.snapshot().document())).bytes))).toEqual(JSON.parse(await readNativeTestFile(exported.bytes)));
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});

it("strictly loads the rich oracle with zero differences and exactly one recorded resource error", async () => {
  const runtime = await createRichEncodingWorkbook();
  try {
    const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {...RICH_ENCODING_OPTIONS, resultAgreement: "strict"}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      expect(loaded.report).toEqual({changedCells: 0, changedFilterRows: 0, changedPivots: 0, droppedClaimCells: 0,
        resourceErrors: 1, samples: [{sheetId: "sheet-1", row: 3, col: 0, reason: "resourceLimit"}],
        semanticsChanged: false, savedSemantics: 2});
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 3, col: 0})?.value).toEqual({kind: "error", type: "#CALC!"});
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 3, col: 1})?.value).toEqual({kind: "error", type: "#DIV/0!"});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
