import {expect, it} from "vitest";
import {axisFormatsEqual, buildRowFormatRuns, buildColumnFormatRuns, findAxisFormat, resolveAuthoredCellFormat} from "../axis-formats";

const runs = [{start: 3, end: 6, format: {bgColor: "#ffffff"}}, {start: 10, end: 11, format: {italic: true}},
  {start: 15, end: 16383, format: {bold: true}}];

it("binary-searches inclusive endpoints and gaps without expanding runs", () => {
  expect([0, 2, 3, 6, 7, 9, 10, 11, 12, 14, 15, 16383, 16384].map(index => findAxisFormat(runs, index)))
    .toEqual([undefined, undefined, {bgColor: "#ffffff"}, {bgColor: "#ffffff"}, undefined, undefined,
      {italic: true}, {italic: true}, undefined, undefined, {bold: true}, {bold: true}, undefined]);
  expect(findAxisFormat(undefined, 0)).toBeUndefined(); expect(findAxisFormat([], 0)).toBeUndefined();
});

it("replaces the column with the row and both with an authored format", () => {
  const rows = [{start: 5, end: 5, format: {bold: true}}];
  expect(resolveAuthoredCellFormat(undefined, rows, runs, 5, 3)).toEqual({bold: true});
  expect(resolveAuthoredCellFormat({italic: true}, rows, runs, 5, 3)).toEqual({italic: true});
  expect(resolveAuthoredCellFormat(undefined, rows, runs, 4, 3)).toEqual({bgColor: "#ffffff"});
  expect(resolveAuthoredCellFormat(undefined, rows, runs, 4, 2)).toBeUndefined();
});

it("coalesces only adjacent deep-equal formats regardless of field order", () => {
  const result = buildRowFormatRuns([
    {start: 0, end: 2, format: {bold: true, bgColor: {kind: "theme", slot: "lt1", tint: 0.5}}},
    {start: 3, end: 6, format: {bgColor: {tint: 0.5, slot: "lt1", kind: "theme"}, bold: true}},
    {start: 7, end: 8, format: {bold: true, bgColor: {kind: "theme", slot: "lt1"}}},
    {start: 10, end: 11, format: {bold: true, bgColor: {kind: "theme", slot: "lt1"}}},
  ]);
  expect(result).toEqual([
    {start: 0, end: 6, format: {bold: true, bgColor: {kind: "theme", slot: "lt1", tint: 0.5}}},
    {start: 7, end: 8, format: {bold: true, bgColor: {kind: "theme", slot: "lt1"}}},
    {start: 10, end: 11, format: {bold: true, bgColor: {kind: "theme", slot: "lt1"}}},
  ]);
  expect(axisFormatsEqual({bold: true}, {italic: true})).toBe(false);
});

it("omits empty axis coverage from documents built with canonical runs", () => {
  const rowFormats = buildRowFormatRuns([]), columnFormats = buildColumnFormatRuns([]);
  expect(rowFormats).toBeUndefined();
  expect(columnFormats).toBeUndefined();
  const sheet = {...(rowFormats === undefined ? {} : {rowFormats}), ...(columnFormats === undefined ? {} : {columnFormats})};
  expect(sheet).toEqual({});
});

it("coalesces explicit-default rows and rejects explicit-default columns", () => {
  expect(buildRowFormatRuns([{start: 0, end: 0, format: {}}, {start: 1, end: 1, format: {}}]))
    .toEqual([{start: 0, end: 1, format: {}}]);
  expect(() => buildColumnFormatRuns([{start: 0, end: 0, format: {}}])).toThrow(TypeError);
});

it("keys nested theme colours canonically despite different insertion order", async () => {
  const {axisFormatKey} = await import("../axis-formats");
  expect(axisFormatKey({bold: true, bgColor: {kind: "theme", slot: "lt1", tint: 0.5}}))
    .toBe('{"bgColor":{"kind":"theme","slot":"lt1","tint":0.5},"bold":true}');
  expect(axisFormatKey({bgColor: {tint: 0.5, slot: "lt1", kind: "theme"}, bold: true}))
    .toBe('{"bgColor":{"kind":"theme","slot":"lt1","tint":0.5},"bold":true}');
});
