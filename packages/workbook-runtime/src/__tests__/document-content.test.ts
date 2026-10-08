import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { decodeDocumentContent } from "../model/document-content";

it("decodes exported numeric, temporal, boolean, text and formula content without reparsing", async () => {
  const runtime = createWorkbookRuntime({settings: {locale: "en-US", dateOrderPreference: "mdy"}}, () => {});
  const inputs = ["12.50%", "1/2/2026", "12:30", "TRUE", "text", "=1/0", "=SUM("];
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: inputs.map((input, row) => ({row, col: 0, input}))})).status).toBe("committed");
  for (const cell of runtime.snapshot().document().sheets["sheet-1"].cells) {
    expect(decodeDocumentContent(JSON.parse(JSON.stringify(cell.data.content)))).toEqual(cell.data.content);
  }
});

it("preserves typed literal inputs and plain error literals without guessing source metadata", () => {
  for (const content of [
    {kind: "literal", input: "=literal text", value: "=literal text"},
    {kind: "literal", input: "", value: null},
    {kind: "literal", input: "#REF!", value: {kind: "error", type: "#REF!"}},
    {kind: "literal", input: "1,25", value: {kind: "number", value: 1.25}},
  ]) expect(decodeDocumentContent(content)).toEqual(content);
});

it.each([
  {}, {kind: "formula", formula: "1+1"}, {kind: "formula", formula: "=1", value: null},
  {kind: "literal", input: 7, value: null}, {kind: "literal", input: "7", value: 7},
  {kind: "literal", input: "x", value: "x", formula: "=1"},
  {kind: "literal", input: "x", value: "x", source: {kind: "formula"}},
  {kind: "literal", input: "x", value: "x", source: {kind: "boolean"}},
  {kind: "literal", input: "TRUE", value: true, source: {kind: "text"}},
  {kind: "literal", input: "1", value: {kind: "number", value: 1}, source: {kind: "number", fractionDigits: -1, isPercent: false}},
  {kind: "literal", input: "1", value: {kind: "number", value: 1}, source: {kind: "number", fractionDigits: 0}},
  {kind: "literal", input: "date", value: {kind: "number", value: 1}, source: {kind: "temporal", temporalKind: "invented"}},
  {kind: "literal", input: "x", value: "x", source: {kind: "text", isPercent: true}},
].map(content => ({content})))("rejects contradictory or malformed content: $content", ({content}) => {
  expect(() => decodeDocumentContent(content)).toThrow(TypeError);
});

it("does not invoke content/source accessors and detaches caller source metadata", () => {
  const getter = vi.fn(() => "text"), source = {};
  Object.defineProperty(source, "kind", {get: getter});
  expect(() => decodeDocumentContent({kind: "literal", input: "x", value: "x", source})).toThrow(TypeError);
  const input = {kind: "literal", input: "12.5", value: {kind: "number", value: 12.5}, source: {kind: "number", fractionDigits: 1, isPercent: false}};
  const result = decodeDocumentContent(input);
  input.source.fractionDigits = 99;
  expect(result).toMatchObject({source: {fractionDigits: 1}});
  expect(Object.isFrozen(result)).toBe(true);
  if (result.kind !== "literal") throw new Error("Expected literal");
  expect(Object.isFrozen(result.source)).toBe(true);
  expect(getter).not.toHaveBeenCalled();
});
