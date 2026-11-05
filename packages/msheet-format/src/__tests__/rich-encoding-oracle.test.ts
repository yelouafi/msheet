import {gzipNativeTestFile, readNativeTestFile} from "./helpers/native-test-file";
import {readCorpusFile} from "./helpers/corpus-files.mjs";
import {projectCorpus} from "./helpers/corpus-projection";
import {RICH_CORPUS_INTENTS} from "./helpers/corpus-workbooks";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import {CALCULATION_SEMANTICS_VERSION, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {createRichEncodingWorkbook, RICH_ENCODING_OPTIONS} from "./helpers/rich-encoding-workbook";

beforeEach(() => vi.stubEnv("TZ", "UTC"));
afterEach(() => vi.unstubAllEnvs());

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
      {row: 8, col: 0, data: {timeZoneOffsetMinutes: 0, time: 1735776000000, randomSeed: 3221225472}},
      {row: 8, col: 1, data: {timeZoneOffsetMinutes: 0, time: 1735776000000, randomSeed: 3221225472}},
    ]);
    expect([snapshot.cell(sheetId, {row: 8, col: 0})?.input, snapshot.cell(sheetId, {row: 8, col: 1})?.input]).toEqual(["=RAND()", "=NOW()"]);
    expect(document.results.evaluation).toEqual({timeZoneOffsetMinutes: 0, time: 1735862400000, randomSeed: 2147483648, calculationSemantics: CALCULATION_SEMANTICS_VERSION});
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

it("exports the committed rich v5 corpus unchanged with complete document agreement", async () => {
  const runtime = await createRichEncodingWorkbook();
  try {
    const document = runtime.snapshot().document(), adapter = new RuntimeMsheetFormatAdapter({...RICH_ENCODING_OPTIONS, resultAgreement: "strict"});
    const exported = await adapter.export(document);
    expect(exported.diagnostics).toEqual([]);
    expect(JSON.parse(await readNativeTestFile(exported.bytes)).version).toBe(5);
    const native = await readCorpusFile("rich", "msheet");
    expect(JSON.parse(await readNativeTestFile(exported.bytes))).toEqual(JSON.parse(native));
    const imported = await adapter.import(await gzipNativeTestFile(native));
    expect(imported.diagnostics).toEqual([]);
    expect(imported.document).toEqual(document);
    const loaded = loadWorkbookRuntime(imported.document, {...RICH_ENCODING_OPTIONS, resultAgreement: "strict"}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      expect(projectCorpus(loaded.runtime.snapshot(), RICH_ENCODING_OPTIONS, RICH_CORPUS_INTENTS)).toEqual(JSON.parse(await readCorpusFile("rich", "results")));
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
        semanticsChanged: false, savedSemantics: CALCULATION_SEMANTICS_VERSION});
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 3, col: 0})?.value).toEqual({kind: "error", type: "#CALC!"});
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 3, col: 1})?.value).toEqual({kind: "error", type: "#DIV/0!"});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
