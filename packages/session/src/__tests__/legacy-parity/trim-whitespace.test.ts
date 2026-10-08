import {expect, it, vi} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../../workbook-session";
import {getWorkbookTrimWhitespaceReadModel} from "../../workbook-trim-whitespace";
const sheetId = "sheet-1";
const area = (r: number, c: number, er = r, ec = c) => ({start: {row: r, col: c}, end: {row: er, col: ec}});
function setup() {return createWorkbookSession({rows: 20, cols: 10}, () => {});}
async function checkHistory(session: ReturnType<typeof setup>, before: ReturnType<ReturnType<typeof setup>["snapshot"]>) {
  const after = session.snapshot();
  expect(after.history.undoDepth).toBe(1);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(after.workbook.document())), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {expect(loaded.session.snapshot().workbook.document()).toEqual(after.workbook.document()); loaded.session.dispose();}
}
it("retains every original literal-space fixture and observes exactly four authored changes across nine cells", async () => {
  const session = setup();
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "  Tea   house  "}, {row: 0, col: 1, input: '="  formula   text  "'},
      {row: 0, col: 2, input: "42"}, {row: 0, col: 5, input: "outside"}, {row: 1, col: 0, input: "   "},
      {row: 1, col: 1, input: "  001  ", interpretation: "text"}, {row: 1, col: 2, input: "  =A1  ", interpretation: "text"},
      {row: 2, col: 0, input: "\tA\t\tB\u00a0\u00a0C\nD", interpretation: "text"},
    ]})).status).toBe("committed");
    await session.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {bold: true}}]});
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [area(0, 0, 2, 2)]}); await session.clearHistory();
    const before = session.snapshot(), model = getWorkbookTrimWhitespaceReadModel(before);
    expect(model).toMatchObject({enabled: true, selectedCellCount: 9});
    expect((await session.execute(model.command!)).status).toBe("committed");
    const after = session.snapshot().workbook, cell = (row: number, col: number) => after.cell(sheetId, {row, col});
    let changed = 0;
    for (let row = 0; row < 3; row++) for (let col = 0; col < 3; col++)
      if (before.workbook.cell(sheetId, {row, col})?.input !== cell(row, col)?.input) changed++;
    expect(changed).toBe(4);
    expect(cell(0, 0)).toMatchObject({input: "Tea house", source: {kind: "text"}, value: "Tea house"});
    expect(cell(0, 1)).toMatchObject({input: '="  formula   text  "', source: {kind: "formula"}, value: "  formula   text  "});
    expect(cell(0, 2)).toMatchObject({source: {kind: "number"}, value: {kind: "number", value: 42}});
    expect(cell(1, 0)).toMatchObject({format: {bold: true}, input: "", value: null});
    expect(cell(1, 1)).toMatchObject({input: "'001", source: {kind: "text"}, value: "001"});
    expect(cell(1, 2)).toMatchObject({input: "'=A1", source: {kind: "text"}, value: "=A1"});
    expect(cell(2, 0)?.value).toBe("\tA\t\tB\u00a0\u00a0C\nD"); expect(cell(0, 5)).toEqual(before.workbook.cell(sheetId, {row: 0, col: 5}));
    await checkHistory(session, before);
  } finally {session.dispose();}
});
it("coalesces the original five-cell table selection and updates headers and dependent formulas", async () => {
  const session = setup();
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "  Product  "}, {row: 0, col: 1, input: " Qty "},
      {row: 1, col: 0, input: "  Tea   leaves "}, {row: 1, col: 1, input: "2"}, {row: 2, col: 0, input: '=A2&"!"'},
    ]});
    expect((await session.execute({kind: "table.create", sheetId, name: "Sales", hasHeaders: true, start: {row: 0, col: 0}, end: {row: 1, col: 1}})).status).toBe("committed");
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [area(0, 0, 1, 1), area(1, 0, 2, 0)]}); await session.clearHistory();
    const before = session.snapshot(), model = getWorkbookTrimWhitespaceReadModel(before);
    expect(model).toMatchObject({enabled: true, selectedCellCount: 5});
    // Table creation already synchronizes canonical column names into header cells.
    expect(before.workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("Product");
    expect(before.workbook.cell(sheetId, {row: 0, col: 1})?.input).toBe("Qty");
    expect((await session.execute(model.command!)).status).toBe("committed");
    const after = session.snapshot().workbook;
    expect(after.tables["table-1"].columns.map(column => column.name)).toEqual(["Product", "Qty"]);
    expect(after.cell(sheetId, {row: 1, col: 0})?.value).toBe("Tea leaves");
    expect(after.cell(sheetId, {row: 2, col: 0})).toMatchObject({input: '=A2&"!"', value: "Tea leaves!"});
    const coords = [{row: 0, col: 0}, {row: 0, col: 1}, {row: 1, col: 0}, {row: 1, col: 1}, {row: 2, col: 0}];
    expect(coords.filter(coord => before.workbook.cell(sheetId, coord)?.input !== after.cell(sheetId, coord)?.input)).toHaveLength(1);
    await checkHistory(session, before);
  } finally {session.dispose();}
});
it("rejects the original text-length violation without trimming its valid neighboring cell", async () => {
  const session = setup();
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: " x "}, {row: 0, col: 1, input: " y "}]});
    expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [area(0, 1)], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "textLength", operator: "equal", operand: {kind: "literal", value: 3}}}})).status).toBe("committed");
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [area(0, 0, 0, 1)]}); await session.clearHistory();
    const before = session.snapshot(), model = getWorkbookTrimWhitespaceReadModel(before), notify = vi.fn(), stop = session.subscribe(notify);
    expect(model).toMatchObject({enabled: true, selectedCellCount: 2});
    expect(await session.execute(model.command!)).toMatchObject({status: "rejected", code: "dataValidation"});
    stop();
    for (const [snapshot] of notify.mock.calls) {expect(snapshot.workbook).toBe(before.workbook); expect(snapshot.history).toEqual(before.history);}
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().selection).toEqual(before.selection);
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe(" x ");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.input).toBe(" y ");
  } finally {session.dispose();}
});
it("collapses internal table-header spaces and rewrites structured references in the same trim commit", async () => {
  const session = setup();
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Tea   type"}, {row: 1, col: 0, input: "Green"}]});
    expect((await session.execute({kind: "table.create", sheetId, name: "Sales", hasHeaders: true, start: {row: 0, col: 0}, end: {row: 1, col: 0}})).status).toBe("committed");
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 0, input: "=Sales[Tea   type]"}]});
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [area(0, 0)]}); await session.clearHistory();
    const before = session.snapshot();
    expect(before.workbook.tables["table-1"].columns[0].name).toBe("Tea   type");
    expect(before.workbook.cell(sheetId, {row: 4, col: 0})?.value).toBe("Green");
    expect((await session.execute(getWorkbookTrimWhitespaceReadModel(before).command!)).status).toBe("committed");
    expect(session.snapshot().workbook.tables["table-1"].columns[0].name).toBe("Tea type");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("Tea type");
    expect(session.snapshot().workbook.cell(sheetId, {row: 4, col: 0})).toMatchObject({input: "=Sales[Tea type]", value: "Green"});
    await checkHistory(session, before);
  } finally {session.dispose();}
});
