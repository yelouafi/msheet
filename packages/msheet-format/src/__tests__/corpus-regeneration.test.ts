import {expect, it} from "vitest";
import {CALCULATION_SEMANTICS_VERSION} from "@msheet/workbook-runtime";
import {CORPUS_WORKBOOKS} from "./helpers/corpus-workbooks";
import {projectCorpus} from "./helpers/corpus-projection";
import {corpusJson, type CorpusProjection} from "./helpers/corpus-projection";
import {planCorpusRegeneration} from "./helpers/corpus-regeneration";

const results: CorpusProjection = {calculationSemantics: CALCULATION_SEMANTICS_VERSION, limits: {}, sheets: {
  "sheet-1": {name: "Sheet1", cells: {A1: {input: "=1+1", value: {kind: "number", value: 2}, spill: null, intent: "Arithmetic result."}}, filteredRows: {}},
}, pivots: {}};
const candidate = {name: "example", native: "new native\n", results, previousNative: "old native\n", previousResults: corpusJson(results)};

it("refuses same-stamp semantic drift with the fixture, address and stamp before returning any writes", () => {
  const changed = {...results, sheets: {"sheet-1": {...results.sheets["sheet-1"], cells: {A1: {...results.sheets["sheet-1"].cells.A1, value: {kind: "number" as const, value: 3}}}}}};
  expect(() => planCorpusRegeneration([candidate, {...candidate, name: "changed", results: changed}])).toThrow(
    `Corpus changed: results changed under calculation stamp ${CALCULATION_SEMANTICS_VERSION}: sheets.sheet-1.cells.A1.value.value; bump CALCULATION_SEMANTICS_VERSION. No files written.`);
});
it("refuses same-stamp semantic drift in historical fixtures", () => {
  const historical = {...results, calculationSemantics: 1};
  const changed = {...historical, sheets: {"sheet-1": {...historical.sheets["sheet-1"], cells: {A1: {
    ...historical.sheets["sheet-1"].cells.A1, value: {kind: "number" as const, value: 3},
  }}}}};
  expect(() => planCorpusRegeneration([{...candidate, results: changed, previousResults: corpusJson(historical)}])).toThrow(
    "Corpus example: results changed under calculation stamp 1: sheets.sheet-1.cells.A1.value.value; bump CALCULATION_SEMANTICS_VERSION. No files written.");
});
it("refuses a stamp-only bump across the complete corpus", () => {
  expect(() => planCorpusRegeneration([{...candidate, previousResults: corpusJson({...results, calculationSemantics: CALCULATION_SEMANTICS_VERSION - 1})}])).toThrow(
    "Calculation stamp bumped with no changed corpus results: add a corpus cell that exhibits this change. No files written.");
});
it("writes changed results and every old stamp together when a bump exhibits a change", () => {
  const previous = {...results, calculationSemantics: CALCULATION_SEMANTICS_VERSION - 1,
    sheets: {"sheet-1": {...results.sheets["sheet-1"], cells: {A1: {...results.sheets["sheet-1"].cells.A1, value: {kind: "number" as const, value: 1}}}}}};
  expect(planCorpusRegeneration([{...candidate, previousResults: corpusJson(previous)},
    {...candidate, name: "unchanged", previousResults: corpusJson({...results, calculationSemantics: CALCULATION_SEMANTICS_VERSION - 1})}])).toEqual([
    {name: "example", native: "new native\n", results: corpusJson(results)}, {name: "unchanged", native: "new native\n", results: corpusJson(results)},
  ]);
});
it("writes only native JSON for a format-only change and preserves existing results bytes", () => {
  expect(planCorpusRegeneration([{...candidate, previousResults: JSON.stringify(results)}])).toEqual([{name: "example", native: "new native\n"}]);
});
it("is idempotent and permits initial command-generated fixtures", () => {
  expect(planCorpusRegeneration([{...candidate, previousNative: "new native\n"}])).toEqual([]);
  expect(planCorpusRegeneration([{name: "example", native: "new native\n", results}])).toEqual([
    {name: "example", native: "new native\n", results: corpusJson(results)},
  ]);
});

it.each(["native", "results"] as const)("refuses an incomplete fixture pair with only %s present before returning any writes", present => {
  const changed = {...results, sheets: {"sheet-1": {...results.sheets["sheet-1"], cells: {A1: {...results.sheets["sheet-1"].cells.A1, value: {kind: "number" as const, value: 3}}}}}};
  expect(() => planCorpusRegeneration([candidate, {...candidate, name: "incomplete", results: changed,
    previousNative: present === "native" ? "old native\n" : undefined,
    previousResults: present === "results" ? corpusJson(results) : undefined}])).toThrow(
    "Corpus incomplete: incomplete fixture pair (native/results). No files written.");
});
it("permits added addresses and newly filtered rows without changing existing results or the stamp", () => {
  const added = {...results, sheets: {"sheet-1": {...results.sheets["sheet-1"], cells: {...results.sheets["sheet-1"].cells,
    A2: {input: "20", value: {kind: "number" as const, value: 20}, spill: null, intent: "New filtered row."}}, filteredRows: {1: true as const}}}};
  expect(planCorpusRegeneration([{...candidate, results: added}])).toEqual([{name: "example", native: "new native\n", results: corpusJson(added)}]);
});
it("R2 throws for a new child without an intent even when the anchor extent is unchanged", async () => {
  const workbook = CORPUS_WORKBOOKS[3], {runtime, intents} = await workbook.create();
  try {
    const snapshot = runtime.snapshot(), document = snapshot.document();
    const previous = projectCorpus(snapshot, workbook.options, intents);
    expect(Object.keys(previous.sheets["sheet-1"].cells)).toHaveLength(40);
    expect(previous.sheets["sheet-1"].cells.G7.spill).toEqual({kind: "anchor", height: 2, width: 1});
    expect(intents["sheet-1"]).not.toHaveProperty("G9");
    const child = {input: "", value: {kind: "number" as const, value: 3}, spill: {kind: "child" as const, anchor: {row: 6, col: 6}}};
    const leaked = {...snapshot,
      document: () => ({...document, results: {...document.results, cells: {...document.results.cells,
        "sheet-1": [...document.results.cells["sheet-1"], {row: 8, col: 6, data: {value: child.value, spill: child.spill}}],
      }}}),
      cell: (sheetId: string, coord: {row: number; col: number}) => sheetId === "sheet-1" && coord.row === 8 && coord.col === 6
        ? child : snapshot.cell(sheetId, coord),
    };
    expect(leaked.document().results.cells["sheet-1"]).toHaveLength(41);
    expect(leaked.cell("sheet-1", {row: 6, col: 6})?.spill).toEqual({kind: "anchor", height: 2, width: 1});
    expect(leaked.cell("sheet-1", {row: 8, col: 6})).toEqual(child);
    expect(() => planCorpusRegeneration([{...candidate, previousResults: corpusJson(previous),
      results: projectCorpus(leaked, workbook.options, intents)}])).toThrow("Missing corpus intent: sheet-1!G9");
  } finally {runtime.dispose();}
});
it("refuses removed addresses under the same stamp", () => {
  const removed = {...results, sheets: {"sheet-1": {...results.sheets["sheet-1"], cells: {}}}};
  expect(() => planCorpusRegeneration([{...candidate, results: removed}])).toThrow(
    `Corpus example: results changed under calculation stamp ${CALCULATION_SEMANTICS_VERSION}: sheets.sheet-1.cells.A1; bump CALCULATION_SEMANTICS_VERSION. No files written.`);
});
it("compares reordered object keys inside Pivot field arrays structurally and writes only native JSON", async () => {
  const workbook = CORPUS_WORKBOOKS[6], {runtime, intents} = await workbook.create();
  try {
    const original = projectCorpus(runtime.snapshot(), workbook.options, intents);
    expect(original.pivots["pivot-1"].fields).toHaveLength(4);
    const reordered = {...original, pivots: {...original.pivots, "pivot-1": {...original.pivots["pivot-1"], fields:
      original.pivots["pivot-1"].fields.map(field => Object.fromEntries(Object.entries(field).reverse()) as typeof field)}}};
    expect(planCorpusRegeneration([{...candidate, results: reordered, previousResults: corpusJson(original)}])).toEqual([{name: "example", native: "new native\n"}]);
  } finally {runtime.dispose();}
});
it("omits Pivot number formats and styles from semantic results and permits presentation-only native writes", async () => {
  const workbook = CORPUS_WORKBOOKS[6], {runtime, intents} = await workbook.create();
  try {
    const snapshot = runtime.snapshot(), original = projectCorpus(snapshot, workbook.options, intents);
    const document = snapshot.document(), pivot = document.results.pivots["pivot-1"];
    expect(pivot.result.measures).toHaveLength(2);
    expect(pivot.result.measures[1].displayFormat).toBe("0.00%");
    expect(original.pivots["pivot-1"].result.measures[1]).not.toHaveProperty("displayFormat");
    expect(original.pivots["pivot-1"].definition).not.toHaveProperty("style");
    const presented = {...document, results: {...document.results, pivots: {...document.results.pivots, "pivot-1": {...pivot,
      result: {...pivot.result, measures: [pivot.result.measures[0], {...pivot.result.measures[1], displayFormat: "0%"}]},
      definition: {...pivot.definition, style: {...pivot.definition.style, bandedRows: true}},
      layout: {...pivot.layout, cells: pivot.layout.cells.map(cell => cell.measureId === "share" ? {...cell, displayFormat: "0%"} : cell)},
    }}}};
    const changed = projectCorpus({...snapshot, document: () => presented}, workbook.options, intents);
    expect(changed).toEqual(original);
    expect(planCorpusRegeneration([{...candidate, results: changed, previousResults: corpusJson(original)}])).toEqual([{name: "example", native: "new native\n"}]);
    const historical = {...original, pivots: presented.results.pivots};
    expect(planCorpusRegeneration([{...candidate, results: historical, previousResults: corpusJson(historical)}])).toEqual([
      {name: "example", native: "new native\n", results: corpusJson(original)},
    ]);
  } finally {runtime.dispose();}
});
