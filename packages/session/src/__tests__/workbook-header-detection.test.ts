import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookCreateTableReadModel} from "../workbook-create-table";
import {getWorkbookRemoveDuplicatesReadModel} from "../workbook-remove-duplicates";

// Not probed: Excel's xlGuess for "My table has headers" / "My data has headers" could not be read through the
// AppleScript bridge (scratchpad excel-probes-12-13.md, Excel 16.114 Mac, 2026-10-22). These pin the reviewed
// heuristic: a first row of text (blank cells neutral) over typed values is a header; all-text or all-typed data keeps
// the previous default (headers); otherwise no headers.
const shapes: readonly [shape: string, tsv: string, hasHeaders: boolean][] = [
  ["text over numbers", "Name\tQty\nTea\t2\nCoffee\t3", true],
  ["text over text", "Name\tCity\nTea\tParis\nCoffee\tRome", true],
  ["all numbers", "1\t2\n3\t4\n5\t6", true],
  ["mixed first row", "Name\t2026\nTea\t2\nCoffee\t3", false],
  // Blank first-row cells are neutral (owner, 2026-10-26): text and blanks over typed values is a header row.
  ["first row with a blank cell", "Name\t\tQty\nTea\tx\t2\nCoffee\ty\t3", true],
  ["blank and number first row", "\t2026\nTea\t2\nCoffee\t3", false],
  ["single text column", "Name\nTea\nCoffee", true],
];

async function sessionWith(tsv: string) {
  const session = createWorkbookSession({rows: 40, cols: 8}, () => {});
  await session.pasteText(tsv);
  session.goTo("A1");
  return session;
}

it.each(shapes)("Create Table guesses headers for %s", async (_shape, tsv, hasHeaders) => {
  const session = await sessionWith(tsv);
  try {
    expect(getWorkbookCreateTableReadModel(session.snapshot()).hasHeaders).toBe(hasHeaders);
  } finally {session.dispose();}
});

it.each(shapes)("Remove Duplicates guesses headers for %s", async (_shape, tsv, hasHeaders) => {
  const session = await sessionWith(tsv);
  try {
    const model = getWorkbookRemoveDuplicatesReadModel(session.snapshot());
    expect(model.input.hasHeaders).toBe(hasHeaders);
    expect(model.command?.operation).toMatchObject({kind: "range.removeDuplicates", hasHeaders});
  } finally {session.dispose();}
});

it("treats dates and booleans below a text row as typed values", async () => {
  const session = await sessionWith("Day\tDone\n2026-01-31\tTRUE\n2026-02-01\tFALSE");
  try {
    expect(getWorkbookCreateTableReadModel(session.snapshot()).hasHeaders).toBe(true);
    // The same values with a typed first row are not headers.
    await session.pasteText("2026-01-30\tdone"); session.goTo("A1");
    expect(getWorkbookCreateTableReadModel(session.snapshot()).hasHeaders).toBe(false);
  } finally {session.dispose();}
});

it("keeps the headers default for a single-row range and samples only the first rows", async () => {
  const session = await sessionWith("Name\t5");
  try {
    session.goTo("A1:B1");
    expect(getWorkbookCreateTableReadModel(session.snapshot()).hasHeaders).toBe(true);
    // Text 21 rows below a typed first row lies outside the sample: the data reads as all numbers (headers default).
    await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      ...Array.from({length: 21}, (_, row) => ({row, col: 0, input: String(row)})), {row: 21, col: 0, input: "x"}, {row: 0, col: 1, input: ""}]});
    session.goTo("A1:A22");
    expect(getWorkbookCreateTableReadModel(session.snapshot()).hasHeaders).toBe(true);
    await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 20, col: 0, input: "x"}]});
    expect(getWorkbookCreateTableReadModel(session.snapshot()).hasHeaders).toBe(false);
  } finally {session.dispose();}
});

it("treats a boolean in the first row as typed: TRUE, Label over FALSE, Value is not a header row in either dialog", async () => {
  const session = await sessionWith("TRUE\tLabel\nFALSE\tValue");
  try {
    expect(getWorkbookCreateTableReadModel(session.snapshot()).hasHeaders).toBe(false);
    expect(getWorkbookRemoveDuplicatesReadModel(session.snapshot()).input.hasHeaders).toBe(false);
  } finally {session.dispose();}
});

it("needs at least one text cell in the first row: an empty first row over mixed data is not a header row", async () => {
  const session = await sessionWith("Name\t1\nTea\t2\nCoffee\t3");
  try {
    await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: ""}, {row: 0, col: 1, input: ""}]});
    session.goTo("A1:B3");
    expect(getWorkbookCreateTableReadModel(session.snapshot()).hasHeaders).toBe(false);
  } finally {session.dispose();}
});

it("does not guess for a table source: the table's own header setting stands", async () => {
  const session = await sessionWith("Name\t2026\nTea\t2\nTea\t2");
  try {
    await session.createTableFromReference("A1:B3", true); session.goTo("A2");
    expect(getWorkbookRemoveDuplicatesReadModel(session.snapshot())).toMatchObject({hasHeadersLocked: true, input: {hasHeaders: true}});
  } finally {session.dispose();}
});
