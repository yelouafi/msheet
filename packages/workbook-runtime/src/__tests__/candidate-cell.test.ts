import { expect, it } from "vitest";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { CellEditor } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import { readCandidateCell } from "../features/candidate-cell";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import type { GeneratedCell, GeneratedSheet } from "../model/generated-sheet";

const budget = () => createCalculationBudget(resolveCalculationLimits());
function store<T>(value: T) { const editor = new CellEditor<T>(null); editor.set(0, 0, value); return editor.finish().cells; }

it("returns detached content and presentation and requires completed formula results", () => {
  const cells = store<AuthoredCell>({content: {kind: "formula", formula: "=1/0"}, format: {bgColor: "#ff0000"}});
  expect(() => readCandidateCell({cells, calculated: null}, 0, 0, budget())).toThrow("no candidate calculation");
  const calculated = store<CalculatedCell>({value: {kind: "error", type: ErrorType.DIV0, message: "Original"}});
  const first = readCandidateCell({cells, calculated}, 0, 0, budget())!;
  expect(first).toMatchObject({input: "=1/0", source: {kind: "formula"}, format: {bgColor: "#ff0000"}});
  expect(first.value).toBeInstanceOf(SpreadsheetError);
  first.format!.bgColor = "#000000"; (first.value as SpreadsheetError).message = "Changed";
  expect(readCandidateCell({cells, calculated}, 0, 0, budget())).toMatchObject({value: {message: "Original"}, format: {bgColor: "#ff0000"}});
});

it("gives spills formula provenance even without an authored cell", () => {
  const calculated = store<CalculatedCell>({value: {kind: "number", value: 9}, spill: {kind: "child", anchor: {row: 2, col: 0}}});
  expect(readCandidateCell({cells: null, calculated}, 0, 0, budget())).toEqual({input: "", value: {kind: "number", value: 9},
    source: {kind: "formula"}, spill: {kind: "child", anchor: {row: 2, col: 0}}});
  const cells = store<AuthoredCell>({content: {kind: "literal", input: "", value: null}, format: {bold: true}});
  expect(readCandidateCell({cells, calculated}, 0, 0, budget())).toMatchObject({value: {value: 9}, format: {bold: true}, source: {kind: "formula"}});
});

it("masks authored content across the whole generated footprint while retaining authored formatting", () => {
  const cells = store<AuthoredCell>({content: {kind: "formula", formula: "=99"}, format: {bgColor: "#ff0000", displayFormat: "0"}});
  const generated = ownData<GeneratedSheet>({cells: store<GeneratedCell>({pivotId: "p", value: {kind: "number", value: 5}, displayFormat: "0.00"}),
    regions: [{sheetId: "s", anchor: {row: 0, col: 0}, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, width: 1, height: 2}]});
  expect(readCandidateCell({cells, calculated: null, generated}, 0, 0, budget())).toEqual({input: "", value: {kind: "number", value: 5},
    format: {bgColor: "#ff0000", displayFormat: "0.00"}});
  expect(readCandidateCell({cells, calculated: null, generated: {...generated, cells: null}}, 0, 0, budget())).toEqual({input: "", value: null,
    format: {bgColor: "#ff0000", displayFormat: "0"}});
  expect(readCandidateCell({cells, calculated: null, generated}, 1, 0, budget())).toEqual({input: "", value: null});
  expect(readCandidateCell({cells, calculated: null, generated}, 2, 0, budget())).toBeUndefined();
});

it("bounds point reads and generated-coverage scans with the caller's shared budget", () => {
  const input = {cells: null, calculated: null};
  for (const row of [-1, NaN, Number.MAX_SAFE_INTEGER]) expect(() => readCandidateCell(input, row, 0, budget())).toThrow("coordinate");
  const limited = createCalculationBudget(resolveCalculationLimits({maxCellReads: 1}));
  expect(readCandidateCell(input, 0, 0, limited)).toBeUndefined();
  expect(() => readCandidateCell(input, 0, 0, limited)).toThrow("maxCellReads");
  const region = {sheetId: "s", anchor: {row: 1, col: 0}, range: {start: {row: 1, col: 0}, end: {row: 1, col: 0}}, width: 1, height: 1};
  expect(() => readCandidateCell({...input, generated: {cells: null, regions: [region, region]}}, 0, 0,
    createCalculationBudget(resolveCalculationLimits({maxDependencyEdges: 1})))).toThrow("maxDependencyEdges");
});
