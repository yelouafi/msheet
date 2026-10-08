import { expect, it } from "vitest";
import { createSelection } from "@msheet/core/selection";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookNameBoxReadModel } from "../workbook-name-box";
const sheetId = "sheet-1";

it("labels exact scoped references and retains immutable earlier models", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const initial = getWorkbookNameBoxReadModel(session.snapshot());
  expect(initial).toMatchObject({label: "A1", name: null, activeCellLabel: "A1"});
  await session.execute({kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 1}});
  session.select(sheetId, {...createSelection({row: 1, col: 1}), ranges: [{start: {row: 1, col: 1}, end: {row: 0, col: 0}}]});
  expect(getWorkbookNameBoxReadModel(session.snapshot())).toMatchObject({label: "Data", selectionLabel: "A1:B2", activeCellLabel: "B2"});
  await session.execute({kind: "name.setRange", name: "Data", sheetId, start: {row: 5, col: 5}, scope: {kind: "worksheet", sheetId}});
  expect(getWorkbookNameBoxReadModel(session.snapshot()).label).toBe("A1:B2");
  session.select(sheetId, {...createSelection({row: 0, col: 0}), ranges: [
    {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 1, col: 1}, end: {row: 1, col: 1}},
  ]});
  expect(getWorkbookNameBoxReadModel(session.snapshot())).toMatchObject({label: "A1", name: null, hasSingleRange: false});
  session.beginEdit("draft"); expect(getWorkbookNameBoxReadModel(session.snapshot()).enabled).toBe(false);
  expect(initial.label).toBe("A1"); session.dispose();
});

it("uses static formula targets but excludes computed and multi-area name placeholders", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  for (const [name, refersTo] of [["Computed", "=1+2"], ["Disjoint", "=Sheet1!$A$1,Sheet1!$C$1"], ["Exact", "=Sheet1!$B$2:$C$3"]])
    expect((await session.execute({kind: "name.setFormula", name, refersTo, sheetId, baseCell: {row: 0, col: 0}})).status).toBe("committed");
  expect(getWorkbookNameBoxReadModel(session.snapshot()).label).toBe("A1");
  session.select(sheetId, {...createSelection({row: 1, col: 1}), ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 2}}]});
  expect(getWorkbookNameBoxReadModel(session.snapshot()).label).toBe("Exact");
  session.dispose();
});
