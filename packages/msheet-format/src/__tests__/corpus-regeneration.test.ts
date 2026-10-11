import {expect, it} from "vitest";
import {CALCULATION_SEMANTICS_VERSION} from "@msheet/workbook-runtime";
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
