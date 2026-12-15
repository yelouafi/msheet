import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1", tableId = "table-1";
async function fixture(calculationLimits?: {maxMaterializedCells?: number}) {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10, ...(calculationLimits === undefined ? {} : {calculationLimits})}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Derived"},
    {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"},
  ]});
  await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  return runtime;
}
it("uses the original footprint to grow both axes and then infer an admitted corner formula", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 0, col: 2, input: "Extra"}, {row: 3, col: 0, input: "4"}, {row: 3, col: 2, input: "=A4*2"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].range.end).toEqual({row: 3, col: 2});
    expect(runtime.snapshot().tables[tableId].columns[2]).toMatchObject({name: "Extra", calculatedFormula: "=A2*2"});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 4});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 2})?.value).toEqual({kind: "number", value: 8});
  } finally {runtime.dispose();}
});
it("stops implicit growth at an unedited row gap", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "cells.editMany", sheetId, writes: [{row: 3, col: 0, input: "4"}, {row: 5, col: 0, input: "6"}]})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].range.end).toEqual({row: 3, col: 1});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})?.value).toEqual({kind: "number", value: 6});
  } finally {runtime.dispose();}
});
it("validates explicit targets after the final column template replaces earlier pasted formulas", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}], condition: {kind: "customFormula", formula: "=B2=6", formulaAnchor: {row: 1, col: 1}}, allowBlank: false, invalidBehavior: "reject",
    }});
    expect((await runtime.execute({kind: "cells.editMany", sheetId, writes: [{row: 1, col: 1, input: "=A2*2"}, {row: 2, col: 1, input: "=A3*3"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 6});
    const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
    expect(await runtime.execute({kind: "cells.editMany", sheetId, writes: [{row: 1, col: 1, input: "7"}, {row: 3, col: 0, input: "4"}]}))
      .toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  } finally {runtime.dispose();}
});
// Command-level resource: the cumulative maxMaterializedCells of the table growth and write work of one grouped edit.
it("rejects exhausted grouped preparation without publishing values or growth", async () => {
  const runtime = await fixture({maxMaterializedCells: 10});
  try {
    const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
    expect(await runtime.execute({kind: "cells.editMany", sheetId, writes: [{row: 3, col: 0, input: "4"}, {row: 3, col: 1, input: "=A4*2"}, {row: 4, col: 0, input: "5"}]}))
      .toMatchObject({status: "rejected", code: "calculationLimit"});
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  } finally {runtime.dispose();}
});
