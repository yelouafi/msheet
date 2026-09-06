import { expect, it } from "vitest";
import { tokenize } from "../tokenizer";
import { parse } from "../parser";
import { encodeStructuredReferenceColumn, decodeStructuredReferenceColumn } from "../structured-reference-syntax";

it("decodes escaped columns while preserving reference area and current-row syntax", () => {
  for (const name of ["[Amount]", "#Totals", "@Amount", "Owner's", "x]y[z", "'[]#@", "a,b:c", "Unit Price"]) {
    const encoded = encodeStructuredReferenceColumn(name);
    expect(decodeStructuredReferenceColumn(encoded)).toBe(name);
    for (const [expression, area] of [[`Sales[${encoded}]`, undefined], [`Sales[[#Data],[${encoded}]]`, "data"], [`Sales[@[${encoded}]]`, "thisRow"]] as const) {
      expect(parse(tokenize(expression))).toMatchObject({type: "structuredReference", tableName: "Sales", columns: [name], ...(area ? {area} : {})});
    }
  }
});

it("keeps escaped range endpoints and subsequent formula tokens distinct", () => {
  expect(parse(tokenize("Sales[@['[Low]:[High']]]+2"))).toMatchObject({type: "binaryOp", left: {type: "structuredReference", area: "thisRow", columns: ["[Low", "High]"]}});
  expect(parse(tokenize("Sales[['[Low]:[High']]]+2"))).toMatchObject({type: "binaryOp", left: {type: "structuredReference", columns: ["[Low", "High]"]}});
  expect(() => tokenize("Sales[Amount']")).toThrow("Unterminated structured reference");
});
