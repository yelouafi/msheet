import { expect, it, vi } from "vitest";
import { resolveValidationList, type ValidationListQueries } from "../features/data-validation-list";
import { createCandidateValidationListReader } from "../create-candidate-validation-list-reader";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareWorkbookCommand } from "../prepare-command";
import { createFormulaEnvironment } from "../formula-environment";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
const queries: ValidationListQueries = {resolveReference: () => ({sheetId: "s", range}), resolveName: () => ({error: "missingNamedRange"}), sheetSize: () => ({rows: 10, cols: 10}),
  readDisplayValue: (_id, row, col) => [[" I ", "ı"], ["", "A"]][row][col]};

it("normalizes literal and reversed rectangular sources in workbook locale and preserves first display spelling", () => {
  const source = {kind: "reference" as const, formula: "=B2:A1"};
  const reversed = {...queries, resolveReference: () => ({sheetId: "s", range: {start: range.end, end: range.start}})};
  expect(resolveValidationList(source, "tr-TR", reversed, budget())).toEqual({values: ["I", "A"]});
  expect(resolveValidationList(source, "en-US", reversed, budget())).toEqual({values: ["I", "ı", "A"]});
  const values = [" A ", "a", "", " B "];
  const result = resolveValidationList({kind: "literal", values}, "en-US", queries, budget());
  values[0] = "Changed";
  expect(result.values).toEqual(["A", "B"]); expect(Object.isFrozen(result.values)).toBe(true);
});

it("distinguishes deleted, missing, invalid and empty sources without reading invalid coordinates", () => {
  const readDisplayValue = vi.fn(() => " "), ports = {...queries, readDisplayValue};
  expect(resolveValidationList({kind: "reference", formula: "=#REF!"}, "en-US", {...ports, resolveReference: () => ({error: "deletedRange"})}, budget())).toMatchObject({error: "deletedRange"});
  expect(resolveValidationList({kind: "namedRange", name: "Gone"}, "en-US", ports, budget())).toMatchObject({error: "missingNamedRange"});
  expect(resolveValidationList({kind: "reference", formula: "=Gone!A1:B2"}, "en-US", {...ports, sheetSize: () => undefined}, budget())).toMatchObject({error: "missingSheet"});
  expect(resolveValidationList({kind: "reference", formula: "=A1:B2"}, "en-US", {...ports, resolveReference: () => ({sheetId: "s", range: {...range, end: {row: -1, col: 1}}})}, budget())).toMatchObject({error: "invalidRange"});
  expect(readDisplayValue).not.toHaveBeenCalled();
  expect(resolveValidationList({kind: "reference", formula: "=A1:B2"}, "en-US", ports, budget())).toEqual({values: [], error: "empty"});
});

it("reserves traversal before callbacks and propagates sticky resource failures", () => {
  const readDisplayValue = vi.fn(() => "X"), limited = budget({maxMaterializedCells: 3});
  expect(() => resolveValidationList({kind: "reference", formula: "=A1:B2"}, "en-US", {...queries, readDisplayValue}, limited)).toThrow("maxMaterializedCells");
  expect(readDisplayValue).not.toHaveBeenCalled();
  expect(() => limited.charge("maxCellReads", 0)).toThrow("maxMaterializedCells");
  const huge = {start: {row: 0, col: 0}, end: {row: Number.MAX_SAFE_INTEGER - 1, col: 1}};
  expect(() => resolveValidationList({kind: "reference", formula: "=A1:B2"}, "en-US", {...queries, readDisplayValue,
    resolveReference: () => ({sheetId: "s", range: huge}), sheetSize: () => ({rows: Number.MAX_SAFE_INTEGER, cols: 2})}, budget({maxMaterializedCells: Number.MAX_SAFE_INTEGER}))).toThrow("maxMaterializedCells");
  expect(readDisplayValue).not.toHaveBeenCalled();
});

it("reads prospective calculated and formatted values while keeping the published version untouched", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  const base = runtime.read();
  const prepared = prepareWorkbookCommand(base, {kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1/4"}, {row: 1, col: 0, input: "=A1*2"}]},
    {kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {displayFormat: "0%"}}]},
  ]}, createFormulaEnvironment([]));
  if (prepared.status !== "prepared") throw new Error(`Unexpected ${prepared.status}`);
  const source = {kind: "reference" as const, formula: "=A1:A2"};
  const resolved = () => ({sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}});
  expect(createCandidateValidationListReader(prepared.state, "sheet-1", budget(), undefined, undefined, resolved)(source)).toEqual({values: ["25%", "0.5"]});
  expect(createCandidateValidationListReader(base.state, "sheet-1", budget(), undefined, undefined, resolved)(source)).toMatchObject({error: "empty"});
  expect(runtime.read()).toBe(base);
});

it("resolves worksheet-scoped names before workbook names and does not mistake formula bases for ranges", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Global"}, {row: 1, col: 0, input: "Local"}]});
  await runtime.execute({kind: "name.setRange", name: "Choices", sheetId: "sheet-1", start: {row: 0, col: 0}});
  await runtime.execute({kind: "name.setRange", name: "Choices", scope: {kind: "worksheet", sheetId: "sheet-1"}, sheetId: "sheet-1", start: {row: 1, col: 0}});
  const read = createCandidateValidationListReader(runtime.read().state, "sheet-1", budget());
  expect(read({kind: "namedRange", name: "Choices"})).toEqual({values: ["Local"]});
  await runtime.execute({kind: "name.remove", name: "Choices", scope: {kind: "worksheet", sheetId: "sheet-1"}});
  expect(read({kind: "namedRange", name: "Choices"})).toEqual({values: ["Local"]});
  expect(createCandidateValidationListReader(runtime.read().state, "sheet-1", budget())({kind: "namedRange", name: "Choices"})).toEqual({values: ["Global"]});
  await runtime.execute({kind: "name.setFormula", name: "Dynamic", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=A1"});
  expect(createCandidateValidationListReader(runtime.read().state, "sheet-1", budget())({kind: "namedRange", name: "Dynamic"})).toMatchObject({error: "unresolved"});
});

it("preflights all areas before reads and preserves area order with value deduplication", () => {
  const source = {kind: "namedRange" as const, name: "Choices"};
  const areas = [{sheetId: "second", range}, {sheetId: "first", range}];
  const read = vi.fn((id: string, row: number, col: number) => id === "second" ? "B" : row === 0 && col === 0 ? "A" : "b");
  const ports = {...queries, resolveName: () => ({areas}), readDisplayValue: read};
  expect(resolveValidationList(source, "en-US", ports, budget())).toEqual({values: ["B", "A"]});
  read.mockClear();
  expect(resolveValidationList(source, "en-US", {...ports, sheetSize: id => id === "first" ? undefined : {rows: 10, cols: 10}}, budget()))
    .toEqual({values: [], error: "missingSheet"});
  expect(read).not.toHaveBeenCalled();
  expect(() => resolveValidationList(source, "en-US", ports, budget({maxMaterializedCells: 7}))).toThrow("Calculation limit");
  expect(read).not.toHaveBeenCalled();
});

it("clips named whole-axis areas to each source grid before reserving traversal", () => {
  const source = {kind: "namedRange" as const, name: "StoredChoices"};
  const ports: ValidationListQueries = {
    resolveName: () => ({areas: [
      {sheetId: "short", range: {start: {row: 0, col: 2}, end: {row: 1048575, col: 2}}},
      {sheetId: "wide", range: {start: {row: 4, col: 0}, end: {row: 4, col: 16383}}},
      {sheetId: "short", range: {start: {row: 199, col: 2}, end: {row: 299, col: 2}}},
    ]}),
    sheetSize: id => id === "short" ? {rows: 20, cols: 4} : {rows: 10, cols: 5},
    readDisplayValue: (id, row, col) => {
      if (id === "short" && row >= 20 || id === "wide" && col >= 5) throw Error("Read outside source grid");
      return id === "short" && row === 1 ? "x" : id === "wide" && col === 4 ? "y" : "";
    },
  };
  expect(resolveValidationList(source, "en-US", ports, budget({maxMaterializedCells: 30}))).toEqual({values: ["x", "y"]});
});
