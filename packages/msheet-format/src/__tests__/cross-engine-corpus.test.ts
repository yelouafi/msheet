import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {CALCULATION_SEMANTICS_VERSION, loadWorkbookRuntime, prepareWorkbookLoad, preparedWorkbookLoadDocument, type WorkbookDocument} from "@msheet/workbook-runtime";
import {decodeNativeDocumentV5, encodeNativeDocumentV5} from "../native-document-v5";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {readCorpusFile} from "./helpers/corpus-files.mjs";
import {gzipNativeTestFile, readNativeTestFile} from "./helpers/native-test-file";
import {corpusAddress, projectCorpus} from "./helpers/corpus-projection";
import {CORPUS_WORKBOOKS} from "./helpers/corpus-workbooks";

type Family = "cell" | "message" | "child" | "filter" | "pivot" | "rand" | "boundary";
type Perturbation = {family: Family; sheetId: string; row: number; col: number; before?: unknown};
const number = (value: number) => ({kind: "number", value});
// Explicit coordinates and literal oracles keep family coverage independent of discovery logic.
const cases: Record<string, {count: number; sheets: Record<string, number>; perturbations: Perturbation[]}> = {
  rich: {count: 5, sheets: {"sheet-1": 16, "sheet-2": 4}, perturbations: [
    {family: "cell", sheetId: "sheet-1", row: 0, col: 4, before: number(1)},
    {family: "message", sheetId: "sheet-1", row: 3, col: 1, before: {kind: "error", type: "#DIV/0!"}},
    {family: "child", sheetId: "sheet-1", row: 0, col: 5, before: number(2)},
    {family: "rand", sheetId: "sheet-1", row: 8, col: 0, before: number(0.5878328636754304)},
    {family: "boundary", sheetId: "sheet-1", row: 3, col: 0, before: {kind: "error", type: "#CALC!"}},
  ]},
  "literals-errors": {count: 2, sheets: {"sheet-1": 18}, perturbations: [
    {family: "cell", sheetId: "sheet-1", row: 0, col: 4, before: number(125)},
    {family: "message", sheetId: "sheet-1", row: 2, col: 2, before: {kind: "error", type: "#NAME?", message: "Unknown function: MissingFunction"}},
  ]},
  "refs-names-tables": {count: 1, sheets: {"sheet-1": 12, "sheet-2": 3, "sheet-3": 8}, perturbations: [
    {family: "cell", sheetId: "sheet-2", row: 0, col: 1, before: number(22)},
  ]},
  "spills-cycles": {count: 3, sheets: {"sheet-1": 40}, perturbations: [
    {family: "cell", sheetId: "sheet-1", row: 0, col: 6, before: number(1)},
    {family: "message", sheetId: "sheet-1", row: 5, col: 0, before: {kind: "error", type: "#SPILL!"}},
    {family: "child", sheetId: "sheet-1", row: 0, col: 1, before: number(12)},
  ]},
  "volatile-limits": {count: 5, sheets: {"sheet-1": 13}, perturbations: [
    {family: "cell", sheetId: "sheet-1", row: 1, col: 0, before: number(10)},
    {family: "message", sheetId: "sheet-1", row: 0, col: 7, before: {kind: "error", type: "#CALC!"}},
    {family: "child", sheetId: "sheet-1", row: 0, col: 3, before: number(0.6488635542336851)},
    {family: "rand", sheetId: "sheet-1", row: 0, col: 0, before: number(0.7041992351878434)},
    {family: "boundary", sheetId: "sheet-1", row: 0, col: 7, before: {kind: "error", type: "#CALC!"}},
  ]},
  "filters-cf": {count: 2, sheets: {"sheet-1": 25, "sheet-2": 1, "sheet-3": 3}, perturbations: [
    {family: "cell", sheetId: "sheet-1", row: 0, col: 4, before: number(55)},
    {family: "filter", sheetId: "sheet-1", row: 1, col: 0},
  ]},
  pivots: {count: 3, sheets: {"sheet-1": 19, "sheet-2": 12, "sheet-3": 4}, perturbations: [
    {family: "cell", sheetId: "sheet-1", row: 0, col: 4, before: number(120)},
    {family: "message", sheetId: "sheet-1", row: 3, col: 4, before: {kind: "error", type: "#REF!", message: 'PivotTable data field "Missing" does not exist.'}},
    {family: "pivot", sheetId: "sheet-2", row: 0, col: 0},
  ]},
  "structural-history": {count: 2, sheets: {"sheet-1": 4, "sheet-2": 4}, perturbations: [
    {family: "cell", sheetId: "sheet-1", row: 4, col: 4, before: number(10)},
    {family: "message", sheetId: "sheet-2", row: 0, col: 1, before: {kind: "error", type: "#REF!"}},
  ]},
};
const counts: Record<Family, {changedCells: number; changedFilterRows: number; changedPivots: number}> = {
  cell: {changedCells: 1, changedFilterRows: 0, changedPivots: 0},
  message: {changedCells: 1, changedFilterRows: 0, changedPivots: 0},
  child: {changedCells: 1, changedFilterRows: 0, changedPivots: 0},
  filter: {changedCells: 0, changedFilterRows: 1, changedPivots: 0},
  pivot: {changedCells: 0, changedFilterRows: 0, changedPivots: 1},
  rand: {changedCells: 1, changedFilterRows: 0, changedPivots: 0},
  boundary: {changedCells: 1, changedFilterRows: 0, changedPivots: 0},
};
const editedCellCounts: Record<string, number> = {rich: 17, "literals-errors": 19, "refs-names-tables": 13,
  "spills-cycles": 41, "volatile-limits": 14, "filters-cf": 26, pivots: 20, "structural-history": 5};
const variantCounts: Record<string, number> = {rich: 17, "literals-errors": 8, "refs-names-tables": 5,
  "spills-cycles": 11, "volatile-limits": 17, "filters-cf": 8, pivots: 11, "structural-history": 8};
const zero = {changedCells: 0, changedFilterRows: 0, changedPivots: 0};

function perturb(document: WorkbookDocument, target: Perturbation) {
  if (target.family === "filter") {
    const rows = document.results.filteredRows[target.sheetId] as Record<number, boolean>;
    expect(rows).toEqual({1: true, 2: true, 4: true, 6: true});
    // Visibility maps store excluded rows only; deleting true flips this row to visible.
    delete rows[1];
  } else if (target.family === "pivot") {
    expect(Object.keys(document.results.pivots)).toEqual(["pivot-1", "pivot-2"]);
    expect(document.pivotSources[document.pivotTables["pivot-1"].sourceId].refreshPolicy).toBe("onSourceChange");
    const cells = document.results.pivots["pivot-1"].result.cells;
    expect(cells).toHaveLength(6);
    expect(cells[0].value).toEqual(number(60));
    (cells[0] as {value: unknown}).value = number(61);
  } else {
    const matches = document.results.cells[target.sheetId].filter(cell => cell.row === target.row && cell.col === target.col);
    expect(matches).toHaveLength(1);
    const data = matches[0].data as {value: unknown; spill?: {kind: string}};
    expect(data.value).toEqual(target.before);
    if (target.family === "child") expect(data.spill?.kind).toBe("child");
    if (target.family === "rand") {
      const formula = document.sheets[target.sheetId].cells.filter(cell => cell.row === target.row && cell.col === target.col);
      expect(formula).toHaveLength(1);
      expect(formula[0].data.content).toEqual({kind: "formula", formula: "=RAND()"});
    }
    const value = data.value as {kind: string; value?: number};
    data.value = target.family === "message" ? {...value, message: "Saved by another engine"}
      : target.family === "boundary" ? number(123) : number(value.value! + 1);
  }
}

beforeEach(() => vi.stubEnv("TZ", "UTC"));
afterEach(() => {vi.restoreAllMocks(); vi.useRealTimers(); vi.unstubAllEnvs();});

it("pins all eight stamped corpus workbooks and all 23 derived-family perturbations", async () => {
  expect(CORPUS_WORKBOOKS.map(workbook => workbook.name)).toEqual([
    "rich", "literals-errors", "refs-names-tables", "spills-cycles", "volatile-limits", "filters-cf", "pivots", "structural-history",
  ]);
  expect(Object.keys(cases)).toHaveLength(8);
  expect(Object.values(cases).flatMap(entry => entry.perturbations)).toHaveLength(23);
  for (const workbook of CORPUS_WORKBOOKS) {
    expect(cases[workbook.name].perturbations).toHaveLength(cases[workbook.name].count);
    const envelope = JSON.parse(await readCorpusFile(workbook.name, "msheet"));
    expect(envelope.document.results.evaluation.calculationSemantics).toBe(CALCULATION_SEMANTICS_VERSION);
  }
});

describe.each(CORPUS_WORKBOOKS)("S7a $name", workbook => {
  const variants = [
    {name: "stamp-only N-1", stamp: CALCULATION_SEMANTICS_VERSION - 1, semanticsChanged: true, target: undefined},
    {name: "stamp-only N+1", stamp: CALCULATION_SEMANTICS_VERSION + 1, semanticsChanged: true, target: undefined},
    ...cases[workbook.name].perturbations.flatMap(target => [
      {name: `${target.family} N-1`, stamp: CALCULATION_SEMANTICS_VERSION - 1, semanticsChanged: true, target},
      {name: `${target.family} N`, stamp: CALCULATION_SEMANTICS_VERSION, semanticsChanged: false, target},
      {name: `${target.family} N+1`, stamp: CALCULATION_SEMANTICS_VERSION + 1, semanticsChanged: true, target},
    ]),
  ];
  it("pins the stamp-only pair and N-1, N, N+1 perturbation variant count", () => {
    expect(variants).toHaveLength(variantCounts[workbook.name]);
  });
  it.each(variants)("E1-E4 $name: recompute restores the oracle; strict rejects only disagreement", async variant => {
    const envelope = JSON.parse(await readCorpusFile(workbook.name, "msheet"));
    const replay = prepareWorkbookLoad(decodeNativeDocumentV5(envelope.document), workbook.options);
    if (replay.status !== "prepared") throw Error(replay.message);
    const document: WorkbookDocument = JSON.parse(JSON.stringify(preparedWorkbookLoadDocument(replay.prepared)));
    const savedEvaluations = JSON.parse(JSON.stringify(document.results.formulaEvaluations));
    (document.results.evaluation as {calculationSemantics: number}).calculationSemantics = variant.stamp;
    if (variant.target) perturb(document, variant.target);
    expect(document.results.formulaEvaluations).toEqual(savedEvaluations);
    const loaded = loadWorkbookRuntime(document, {...workbook.options, resultAgreement: "recompute"}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    const generated = await workbook.create();
    try {
      const expectedCounts = variant.target ? counts[variant.target.family] : zero;
      const projection = projectCorpus(loaded.runtime.snapshot(), workbook.options, generated.intents);
      expect(Object.keys(projection.sheets).sort()).toEqual(Object.keys(cases[workbook.name].sheets).sort());
      for (const [sheetId, count] of Object.entries(cases[workbook.name].sheets)) expect(Object.keys(projection.sheets[sheetId].cells)).toHaveLength(count);
      expect(projection).toEqual(JSON.parse(await readCorpusFile(workbook.name, "results")));
      expect(loaded.report).toMatchObject({...expectedCounts, droppedClaimCells: 0, resourceErrors: workbook.resourceErrors,
        semanticsChanged: variant.semanticsChanged, savedSemantics: variant.stamp});
      const bytes = await gzipNativeTestFile(JSON.stringify({...envelope, document: encodeNativeDocumentV5(document)}));
      const adapter = new RuntimeMsheetFormatAdapter({...workbook.options, resultAgreement: "strict"});
      if (variant.target) {
        const strict = loadWorkbookRuntime(document, {...workbook.options, resultAgreement: "strict"}, error => {throw error;});
        expect(strict).toMatchObject({status: "rejected", code: "invalidDocument"});
        // v5 never saves these perturbed outputs. Its import derives the oracle from retained inputs.
        const native = await adapter.import(bytes);
        expect(native.diagnostics).toEqual([]);
        const reopened = loadWorkbookRuntime(native.document, workbook.options, error => {throw error;});
        if (reopened.status !== "loaded") throw Error(reopened.message);
        try {expect(projectCorpus(reopened.runtime.snapshot(), workbook.options, generated.intents)).toEqual(projection);}
        finally {reopened.runtime.dispose();}
      } else {
        // E3 pair: N-1 AND N+1 import strictly, semanticsChanged:true AND zero changes.
        expect((await adapter.import(bytes)).diagnostics).toEqual([]);
        const strict = loadWorkbookRuntime(document, {...workbook.options, resultAgreement: "strict"}, error => {throw error;});
        expect(strict.status).toBe("loaded");
        if (strict.status !== "loaded") throw new Error(strict.message);
        try {expect(strict.report).toMatchObject({...zero, semanticsChanged: true, savedSemantics: variant.stamp});}
        finally {strict.runtime.dispose();}
      }
    } finally {loaded.runtime.dispose(); generated.runtime.dispose();}
  });
  it.each(variants)("E5 $name: an ordinary edit exports the current stamp and generator-plus-edit results", async variant => {
    const envelope = JSON.parse(await readCorpusFile(workbook.name, "msheet"));
    const replay = prepareWorkbookLoad(decodeNativeDocumentV5(envelope.document), workbook.options);
    if (replay.status !== "prepared") throw Error(replay.message);
    const document: WorkbookDocument = JSON.parse(JSON.stringify(preparedWorkbookLoadDocument(replay.prepared)));
    (document.results.evaluation as {calculationSemantics: number}).calculationSemantics = variant.stamp;
    if (variant.target) perturb(document, variant.target);
    const loaded = loadWorkbookRuntime(document, {...workbook.options, resultAgreement: "recompute"}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    const generated = await workbook.create();
    const adapter = new RuntimeMsheetFormatAdapter({...workbook.options, resultAgreement: "strict"});
    try {
      // E5: identical ordinary commands on the loaded and command-generated workbooks.
      vi.useFakeTimers({toFake: ["Date"]});
      vi.setSystemTime(1767225600000);
      vi.spyOn(Math, "random").mockReturnValue(0.5);
      const command = {kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 19, col: 11, input: "7"}]};
      expect((await loaded.runtime.execute(command)).status).toBe("committed");
      expect((await generated.runtime.execute(command)).status).toBe("committed");
      const intents = {...generated.intents, "sheet-1": {...generated.intents["sheet-1"], L20: "S7 ordinary edit."}};
      const edited = projectCorpus(loaded.runtime.snapshot(), workbook.options, intents);
      expect(edited.sheets["sheet-1"].cells[corpusAddress(19, 11)]).toEqual({input: "7", value: number(7), spill: null, intent: "S7 ordinary edit."});
      expect(Object.keys(edited.sheets["sheet-1"].cells)).toHaveLength(editedCellCounts[workbook.name]);
      expect(edited).toEqual(projectCorpus(generated.runtime.snapshot(), workbook.options, intents));
      const exported = await adapter.export(loaded.runtime.snapshot().document());
      expect(exported.diagnostics).toEqual([]);
      const exportedEnvelope = JSON.parse(await readNativeTestFile(exported.bytes));
      expect(exportedEnvelope.document.results.evaluation.calculationSemantics).toBe(CALCULATION_SEMANTICS_VERSION);
      const reopened = loadWorkbookRuntime(decodeNativeDocumentV5(exportedEnvelope.document), {...workbook.options, resultAgreement: "strict"}, error => {throw error;});
      expect(reopened.status).toBe("loaded");
      if (reopened.status !== "loaded") throw new Error(reopened.message);
      try {expect(projectCorpus(reopened.runtime.snapshot(), workbook.options, intents)).toEqual(edited);}
      finally {reopened.runtime.dispose();}
    } finally {loaded.runtime.dispose(); generated.runtime.dispose();}
  });
});
