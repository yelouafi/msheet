import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { expect, it, vi } from "vitest";
import { decodeDocumentHyperlink, decodeDocumentNote } from "../model/document-annotations";

it("owns explicit hyperlink name scopes, including broken identities, and rejects malformed scope objects", () => {
  const budget = () => createCalculationBudget(resolveCalculationLimits());
  const scope = {kind: "worksheet", sheetId: "missing"};
  const decoded = decodeDocumentHyperlink({kind: "namedRange", name: "Place", scope}, budget());
  scope.sheetId = "changed";
  expect(decoded).toEqual({kind: "namedRange", name: "Place", scope: {kind: "worksheet", sheetId: "missing"}});
  const getter = vi.fn(() => "workbook");
  for (const scope of [{kind: "other"}, {kind: "worksheet", sheetId: ""}, {kind: "workbook", sheetId: "extra"}, {get kind() {return getter();}}])
    expect(() => decodeDocumentHyperlink({kind: "namedRange", name: "Place", scope}, budget())).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentHyperlink({kind: "namedRange", name: "Place", scope: {kind: "worksheet", sheetId: "long-owner"}},
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 1})))).toThrow("Calculation limit");
});

it("preserves note text and author exactly as owned data", () => {
  const input = {author: " Author ", text: "\nNote\n"}, note = decodeDocumentNote(input);
  input.text = "Changed";
  expect(note).toEqual({author: " Author ", text: "\nNote\n"});
  expect(Object.isFrozen(note)).toBe(true);
  expect(decodeDocumentNote({author: "", text: ""})).toEqual({author: "", text: ""});
});

it.each([
  {kind: "external", target: "https://example.com/file", location: "part", tooltip: "Tip", display: "Label"},
  {kind: "external", target: "mailto:person@example.com"},
  {kind: "namedRange", name: "Totals", tooltip: ""},
  {kind: "range", sheetId: "sheet-2", range: {start: {row: 9, col: 5}, end: {row: 1, col: 0}}, display: "Go"},
].map(link => ({link})))("preserves each hyperlink variant: $link", ({link}) => {
  const result = decodeDocumentHyperlink(link, createCalculationBudget(resolveCalculationLimits()));
  expect(JSON.parse(JSON.stringify(result))).toEqual(link);
  expect(Object.isFrozen(result)).toBe(true);
  if (result.kind === "range") {
    expect(Object.isFrozen(result.range!.start)).toBe(true);
    expect(result.range!.start.row).toBe(9);
  }
});

it.each([
  {kind: "external", target: ""}, {kind: "external", target: "x", name: "conflict"},
  {kind: "external", target: "x", tooltip: 1}, {kind: "external", target: "x", location: {}},
  {kind: "namedRange", name: ""}, {kind: "range", sheetId: "s", range: {start: {row: -1, col: 0}, end: {row: 0, col: 0}}},
  {kind: "range", sheetId: "s", range: {start: {row: 0.5, col: 0}, end: {row: 0, col: 0}}},
  {kind: "range", sheetId: "s", range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}, sheet: "different"}},
].map(link => ({link})))("rejects malformed or contradictory link data: $link", ({link}) => {
  expect(() => decodeDocumentHyperlink(link, createCalculationBudget(resolveCalculationLimits()))).toThrow(TypeError);
});

it("rejects malformed notes and annotation accessors without invocation", () => {
  for (const note of [null, {author: "A"}, {author: 1, text: "T"}, {author: "A", text: "T", extra: true}]) {
    expect(() => decodeDocumentNote(note)).toThrow(TypeError);
  }
  const getter = vi.fn(() => "T"), note = {author: "A"}, link = {kind: "external"};
  Object.defineProperty(note, "text", {get: getter});
  Object.defineProperty(link, "target", {get: getter});
  expect(() => decodeDocumentNote(note)).toThrow(TypeError);
  expect(() => decodeDocumentHyperlink(link, createCalculationBudget(resolveCalculationLimits()))).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
});

it("owns multi-area hyperlink targets without requiring a live target worksheet", () => {
  const budget = () => createCalculationBudget(resolveCalculationLimits());
  const areas = [{start: {row: 1, col: 0}, end: {row: 2, col: 0}}, {start: {row: 5, col: 0}, end: {row: 6, col: 0}}];
  const input = {kind: "range", sheetId: "missing", areas, display: "Go", tooltip: "Tip"};
  const result = decodeDocumentHyperlink(input, budget());
  expect(result).toEqual(input); areas[0].end.row = 99;
  expect(result).toMatchObject({areas: [{end: {row: 2}}, {end: {row: 6}}]});
  expect(() => decodeDocumentHyperlink({...input, range: areas[0]}, budget())).toThrow(TypeError);
  expect(() => decodeDocumentHyperlink({...input, areas: []}, budget())).toThrow(TypeError);
  expect(() => decodeDocumentHyperlink(input, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("Calculation limit");
});
