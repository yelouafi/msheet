import {expect, it, vi} from "vitest";
import {parseXlsxWorkbook} from "../index";
import {createInteropReferenceWorkbook} from "./fixtures/runtime-interop-references";
vi.mock("@msheet/workbook", () => {throw Error("Reference fixtures must use current runtime commands.");});
it("preserves external validation definitions, owners and lookup values", async () => {
  const exported = await createInteropReferenceWorkbook("validation"), parsed = await parseXlsxWorkbook(exported.bytes);
  expect(exported.warnings).toEqual([]); expect(parsed.warnings).toEqual([]);
  const {sheets, sheetOrder} = parsed.document;
  expect(sheetOrder.map(id => sheets[id].name)).toEqual(["Rules", "Lookup Values"]);
  expect(sheets["sheet-1"].dataValidationRules).toEqual([
    expect.objectContaining({allowBlank: true, invalidBehavior: "reject", ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
      condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "literal", value: 0}}}),
    expect.objectContaining({allowBlank: true, invalidBehavior: "reject", ranges: [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}],
      condition: {kind: "list", source: {kind: "range", sheetId: "sheet-2", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}}}}),
  ]);
  expect([0, 1, 2].map(row => sheets["sheet-2"].cells[row + ",0"].value)).toEqual(["Draft", "Approved", "Rejected"]);
});
it("preserves all three external hyperlink destinations and named target", async () => {
  const exported = await createInteropReferenceWorkbook("hyperlinks"), parsed = await parseXlsxWorkbook(exported.bytes);
  expect(exported.warnings).toEqual([]); expect(parsed.warnings).toEqual([]);
  const {sheets, sheetOrder} = parsed.document;
  expect(sheetOrder.map(id => sheets[id].name)).toEqual(["Links", "Target Sheet"]);
  expect([0, 1, 2].map(row => sheets["sheet-1"].cells[row + ",0"].hyperlink)).toEqual([
    {kind: "external", target: "https://example.com/msheet", tooltip: "Open example", display: "External metadata"},
    {kind: "range", sheetId: "sheet-2", range: {start: {row: 2, col: 1}, end: {row: 3, col: 2}}},
    {kind: "namedRange", name: "NamedDestination"},
  ]);
  expect(parsed.document.namedRanges?.NAMEDDESTINATION).toMatchObject({name: "NamedDestination", sheetId: "sheet-2", start: {row: 4, col: 2}, end: {row: 4, col: 2}});
});
