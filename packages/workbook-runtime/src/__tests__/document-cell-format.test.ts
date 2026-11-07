import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeConcreteRuleFormat, decodeDocumentCellFormat, prepareAuthoredFormatPatch } from "../model/authored-cell-format";

it("shares canonical formatting semantics with commands across every authored field", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  const format = {bold: false, italic: true, underline: true, strikethrough: false, locked: false, hiddenFormula: true,
    fontFamily: "  Arial  ", fontSize: 80, indent: 20, displayFormat: "  0.00  ", displayFormatSource: "auto" as const,
    textColor: "#ABC", bgColor: "#123", align: "right" as const, verticalAlign: "middle" as const, wrapStyle: "wrap" as const};
  expect((await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format}]})).status).toBe("committed");
  const saved = runtime.snapshot().document().sheets["sheet-1"].cells[0].data.format;
  expect(decodeDocumentCellFormat(format)).toEqual(saved);
  expect(decodeDocumentCellFormat(JSON.parse(JSON.stringify(saved)))).toEqual(saved);
  expect(saved).toMatchObject({bold: false, textColor: "#aabbcc", bgColor: "#112233", fontFamily: "Arial"});
  expect(Object.isFrozen(decodeDocumentCellFormat(format))).toBe(true);
});

it.each([null, [], {bold: "true"}, {fontSize: Infinity}, {bgColor: "invalid"}, {displayFormatSource: "manual"},
  {align: "diagonal"}, {dataBar: {ratio: 0.5}}, {iconSet: {}}, {unknown: true}, {bold: null}].map(format => ({format})))(
  "rejects malformed or derived authored formatting: $format", ({format}) => {
    expect(() => decodeDocumentCellFormat(format)).toThrow(TypeError);
  },
);

it("keeps deletion markers command-only while retaining false and omitted values", () => {
  expect(prepareAuthoredFormatPatch({bold: null, italic: false})).toEqual({bold: undefined, italic: false});
  expect(() => decodeDocumentCellFormat({bold: null})).toThrow(TypeError);
  expect(decodeDocumentCellFormat({bold: false, italic: undefined})).toEqual({bold: false});
  expect(decodeDocumentCellFormat({})).toEqual({});
  expect(decodeConcreteRuleFormat({})).toBeUndefined();
});

it("rejects accessors without executing them in either path", () => {
  const getter = vi.fn(() => true), format = {};
  Object.defineProperty(format, "bold", {get: getter});
  expect(() => decodeDocumentCellFormat(format)).toThrow(TypeError);
  expect(() => prepareAuthoredFormatPatch(format)).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
});
