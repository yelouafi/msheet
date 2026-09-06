import { expect, it } from "vitest";
import { createWorkbookRuntime, type WorkbookCommand, type SingleWorkbookCommand } from "../index";
const sheetId = "sheet-1", point = {row: 0, col: 0};
async function fixture(refersTo: string) {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const commands: WorkbookCommand[] = [
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "0.25"}, {row: 1, col: 1, input: "B"}]},
    {kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {displayFormat: "0%"}}]},
    {kind: "name.setFormula", name: "Choices", sheetId, baseCell: point, refersTo},
    {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: point, end: {row: 1, col: 0}}], allowBlank: false,
      invalidBehavior: "reject", condition: {kind: "list", source: {kind: "namedRange", name: "Choices"}}}},
  ];
  for (const command of commands) expect((await runtime.execute(command)).status).toBe("committed");
  return runtime;
}
const write = (input: string, row = 0): SingleWorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col: 0, input}]});

it("uses the formatted cells of formula-defined ranges rather than the name's base cell", async () => {
  const runtime = await fixture("=$B$1:$B$2");
  expect((await runtime.execute(write("25%"))).status).toBe("committed");
  expect((await runtime.execute(write("B"))).status).toBe("committed");
  const before = runtime.snapshot();
  expect((await runtime.execute(write("0.25"))).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
});

it("preserves single-cell reference names and translates relative names at the input coordinate", async () => {
  const runtime = await fixture("=B1");
  expect((await runtime.execute(write("25%"))).status).toBe("committed");
  expect((await runtime.execute(write("B", 1))).status).toBe("committed");
  expect((await runtime.execute(write("25%", 1))).status).toBe("rejected");
});

it("follows nested names and prospective source edits in the same batch", async () => {
  const runtime = await fixture("=IndirectChoices");
  await runtime.execute({kind: "name.setFormula", name: "IndirectChoices", sheetId, baseCell: point, refersTo: "=$B$2"});
  expect((await runtime.execute({kind: "workbook.batch", commands: [write("Changed"),
    {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "Changed"}]}]})).status).toBe("committed");
});

it("reports scalar, cyclic and invalid formula names as unresolved without publishing", async () => {
  for (const refersTo of ['="B"', "=Choices", "=1/0"]) {
    const runtime = await fixture(refersTo), before = runtime.snapshot();
    expect(await runtime.execute(write("B"))).toMatchObject({status: "rejected", code: "dataValidation", validation: [{sourceError: "unresolved"}]});
    expect(runtime.snapshot()).toBe(before);
  }
});

it("accepts exact union-name members without admitting gap cells", async () => {
  const runtime = await fixture("=($B$1:$B$1,$B$3:$B$3)");
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "Last"}]})).status).toBe("committed");
  expect((await runtime.execute(write("25%"))).status).toBe("committed");
  expect((await runtime.execute(write("Last"))).status).toBe("committed");
  const before = runtime.snapshot();
  expect(await runtime.execute(write("B"))).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(runtime.snapshot()).toBe(before);
});

it("resolves union-name areas on separate worksheets in the final batch candidate", async () => {
  const runtime = await fixture("=($B$1:$B$1,Other!$A$1:$A$1)");
  await runtime.execute({kind: "sheet.create", name: "Other"});
  expect((await runtime.execute({kind: "workbook.batch", commands: [write("Remote"),
    {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "Remote"}]}]})).status).toBe("committed");
  expect((await runtime.execute(write("25%"))).status).toBe("committed");
});
