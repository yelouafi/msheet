import {expect, it} from "vitest";
import {planMapRuntimeXlsxFormulas} from "../runtime-xlsx-formulas";
import type {ParsedXlsxWorkbook} from "../xlsx-codec";

const documentWithFormulas = (count: number) => ({
  sheets: {s1: {cells: Object.fromEntries(Array.from({length: count}, (_, row) => [`${row}`, {input: `=A${row}`, source: {kind: "formula"}}]))}},
}) as unknown as ParsedXlsxWorkbook["document"];
const rewritten = (document: ParsedXlsxWorkbook["document"]) =>
  Object.values(document.sheets["s1"].cells).filter(cell => cell.input.endsWith("!")).length;

it("suspends partway through a sheet with over 1,024 formulas and stops rewriting when cancelled", () => {
  const document = documentWithFormulas(3000), seen: number[] = [];
  const plan = planMapRuntimeXlsxFormulas(document, input => `${input}!`);
  // Sheet boundary, then one pause per 1,024 cells.
  for (let step = plan.next(); !step.done; step = plan.next()) {
    seen.push(rewritten(document));
    if (seen.length === 3) {plan.return(undefined); break;}
  }
  expect(seen).toEqual([0, 1023, 2047]);
  // The cancelled plan rewrote no further cells.
  expect(rewritten(document)).toBe(2047);
  expect(plan.next()).toEqual({done: true, value: undefined});
  expect(rewritten(document)).toBe(2047);
});

it("completes all rewrites when driven to the end", () => {
  const document = documentWithFormulas(3000), plan = planMapRuntimeXlsxFormulas(document, input => `${input}!`);
  let pauses = 0;
  for (let step = plan.next(); !step.done; step = plan.next()) pauses++;
  expect(pauses).toBe(3);
  expect(rewritten(document)).toBe(3000);
});
