import {expect, it} from "vitest";
import {decodeDocumentContent} from "../model/document-content";
import {CalculationLimitError, createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {packAuthoredCellPages, planAuthoredCellPages} from "../authored-cell-pages";
import {importWorkbookRangeDocument, exportWorkbookRangeDocument} from "../workbook-range-document";
import {decodeDocumentTableColumns} from "../features/document-table-columns";
import {equalLiteralText} from "../model/equal-literal-text";
import {storedCells} from "../internal/cell-store";

const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const literal = (runs: unknown = [{text: "abc", font: {bold: true}}, {text: "def"}]) =>
  ({kind: "literal", input: "'abcdef", value: "abcdef", source: {kind: "text"}, runs});
it("accepts explicit text whose input has an apostrophe and validates all font fields", () => {
  const content = literal([{text: "abcdef", font: {bold: false, italic: true, underline: false, strikethrough: true,
    fontFamily: "Arial", fontSize: 20, textColor: "#ff0000", vertAlign: "superscript"}}]);
  expect(decodeDocumentContent(content, budget())).toEqual(content);
});
it.each([
  {name: "concatenation", content: literal([{text: "wrong"}])},
  {name: "empty run", content: literal([{text: ""}, {text: "abcdef"}])},
  {name: "empty list", content: literal([])},
  {name: "unknown run key", content: literal([{text: "abcdef", extra: true}])},
  {name: "unknown font key", content: literal([{text: "abcdef", font: {shadow: true}}])},
  {name: "non-string text", content: literal([{text: 1}])},
  {name: "formula", content: {kind: "formula", formula: "=A1", runs: [{text: "abcdef"}]}},
  {name: "non-text source", content: {...literal(), source: undefined}},
  {name: "boolean source", content: {...literal(), value: true, source: {kind: "boolean"}}},
  {name: "non-string value", content: {...literal(), value: {kind: "number", value: 7}}},
])("rejects $name", ({content}) => {expect(() => decodeDocumentContent(content, budget())).toThrow(TypeError);});
it.each([
  ["bold", "yes"], ["italic", 1], ["underline", null], ["strikethrough", "true"], ["fontFamily", 12],
  ["fontSize", "20"], ["fontSize", Infinity], ["textColor", 7], ["textColor", null], ["vertAlign", "baseline"],
])("rejects invalid font %s = %s", (key, value) => {
  expect(() => decodeDocumentContent(literal([{text: "abcdef", font: {[key]: value}}]), budget())).toThrow(TypeError);
});
it("merges adjacent equal fonts independent of key order and drops single fontless runs", () => {
  expect(decodeDocumentContent(literal([{text: "ab", font: {bold: true, italic: false}},
    {text: "cd", font: {italic: false, bold: true}}, {text: "ef"}]), budget())).toEqual({kind: "literal", input: "'abcdef",
    value: "abcdef", source: {kind: "text"}, runs: [{text: "abcd", font: {bold: true, italic: false}}, {text: "ef"}]});
  expect(decodeDocumentContent(literal([{text: "abc", font: {}}, {text: "def"}]), budget())).toEqual({kind: "literal",
    input: "'abcdef", value: "abcdef", source: {kind: "text"}});
});
it("charges decode budgets per run and per run-text length", () => {
  expect(() => decodeDocumentContent(literal(), budget({maxMaterializedCells: 1}))).toThrow("maxMaterializedCells");
  expect(() => decodeDocumentContent(literal(), budget({maxExpressionSteps: 5}))).toThrow("maxExpressionSteps");
  const meter = budget({maxMaterializedCells: 2, maxExpressionSteps: 6});
  expect(decodeDocumentContent(literal(), meter)).toEqual(literal());
  expect(meter.remaining("maxMaterializedCells")).toBe(0);
  expect(meter.remaining("maxExpressionSteps")).toBe(0);
});
it("decodes a dense page with one rich cell through full validation and rejects invalid runs", () => {
  const cells = Array.from({length: 8}, (_, row) => ({row, col: 0, data: {content: row === 4 ? literal() :
    {kind: "literal", input: "plain", value: "plain", source: {kind: "text"}}}}));
  const decode = (input: unknown) => {
    const plan = planAuthoredCellPages(input, {rows: 10, cols: 10}, budget());
    let step = plan.next(); while (!step.done) step = plan.next(); return [...storedCells(step.value)];
  };
  const pages = packAuthoredCellPages(cells as never);
  const decoded = decode(pages);
  expect(decoded).toHaveLength(8);
  expect(decoded.find(([row]) => row === 4)?.[2]).toEqual({content: literal()});
  cells[4].data.content = literal([{text: "mismatch"}]);
  expect(() => decode(packAuthoredCellPages(cells as never))).toThrow("Rich text runs disagree with the literal value.");
});

it("header equality compares literal value and text source instead of editor syntax", () => {
  expect(equalLiteralText({kind: "literal", input: "'1234", value: "1234", source: {kind: "text"},
    runs: [{text: "1234", font: {bold: true}}]}, {kind: "literal", input: "1234", value: "1234", source: {kind: "text"}})).toBe(true);
  expect(equalLiteralText({kind: "literal", input: "1234", value: "other", source: {kind: "text"}},
    {kind: "literal", input: "1234", value: "1234", source: {kind: "text"}})).toBe(false);
  expect(equalLiteralText({kind: "literal", input: "1234", value: "1234"},
    {kind: "literal", input: "1234", value: "1234", source: {kind: "text"}})).toBe(false);
});
it("normalizes short RGB run colors and rejects malformed RGB", () => {
  expect(decodeDocumentContent(literal([{text: "abcdef", font: {textColor: "#F00"}}]), budget())).toEqual({kind: "literal",
    input: "'abcdef", value: "abcdef", source: {kind: "text"}, runs: [{text: "abcdef", font: {textColor: "#ff0000"}}]});
  expect(() => decodeDocumentContent(literal([{text: "abcdef", font: {textColor: "#gggggg"}}]), budget())).toThrow(TypeError);
});
it.each([
  {limit: "maxMaterializedCells" as const, pageLimit: 9, recordLimit: 2},
  {limit: "maxExpressionSteps" as const, pageLimit: 5, recordLimit: 5},
])("forwards $limit to run decoding through packed pages, clipboard ranges and table overrides", ({limit, pageLimit, recordLimit}) => {
  const plain = {kind: "literal" as const, input: "abcdef", value: "abcdef", source: {kind: "text" as const}};
  const decodePage = (rich: boolean) => {
    const cells = Array.from({length: 8}, (_, row) => ({row, col: 0, data: {content: rich && row === 4 ? literal() : plain}}));
    const pages = packAuthoredCellPages(cells as never);
    expect(pages.pages).toHaveLength(1); expect(pages.pages[0]).toHaveLength(8);
    const plan = planAuthoredCellPages(pages, {rows: 10, cols: 1}, budget({[limit]: pageLimit}));
    let step = plan.next(); while (!step.done) step = plan.next();
    return [...storedCells(step.value)];
  };
  expect(decodePage(false)).toHaveLength(8);
  expect(() => decodePage(true)).toThrow(new CalculationLimitError(limit));
  const rangeDocument = (content: unknown) => ({range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}},
    sheet: {id: "sheet-1", name: "Sheet1", gridRows: 10, gridCols: 1, borderEdges: {}, cells: [{row: 0, col: 0, data: {content}}]}});
  const clipboard = importWorkbookRangeDocument(rangeDocument(plain), {[limit]: recordLimit});
  expect(exportWorkbookRangeDocument(clipboard).sheet.cells).toEqual([{row: 0, col: 0, data: {content: plain}}]);
  expect(() => importWorkbookRangeDocument(rangeDocument(literal()), {[limit]: recordLimit})).toThrow(new CalculationLimitError(limit));
  const columns = (content: unknown) => [{id: "column-1", name: "Header", index: 0, totalOverride: content}];
  expect(decodeDocumentTableColumns(columns(plain), 1, {firstRow: 1, lastRow: 2}, budget({[limit]: recordLimit}))).toEqual(columns(plain));
  expect(() => decodeDocumentTableColumns(columns(literal()), 1, {firstRow: 1, lastRow: 2}, budget({[limit]: recordLimit})))
    .toThrow(new CalculationLimitError(limit));
});
