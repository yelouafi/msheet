import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookCellShiftDialogReadModel} from "../workbook-cell-shift-dialog";

const sheetId = "sheet-1";
function setup(range: {start: {row: number; col: number}; end: {row: number; col: number}}) {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  session.select(sheetId, {activeCell: range.start, ranges: [range]});
  return session;
}

it.each([
  {shape: "tall", range: {start: {row: 1, col: 1}, end: {row: 4, col: 1}}, insert: "right", remove: "left"},
  {shape: "wide", range: {start: {row: 1, col: 1}, end: {row: 1, col: 4}}, insert: "down", remove: "up"},
])("falls back to the shape's preferred direction when no option is enabled ($shape selection)", ({range, insert, remove}) => {
  const session = setup(range);
  session.beginEdit("draft");
  const dialogInsert = getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert");
  const dialogDelete = getWorkbookCellShiftDialogReadModel(session.snapshot(), "delete");
  expect(dialogInsert.enabled).toBe(false);
  expect(dialogInsert.options.map(option => option.enabled)).toEqual([false, false, false, false]);
  expect(dialogInsert.defaultOptionId).toBe(insert);
  expect(dialogDelete.enabled).toBe(false);
  expect(dialogDelete.defaultOptionId).toBe(remove);
  session.dispose();
});

it("lists delete options with their direction ids and preferred default once availability is checked", async () => {
  const session = setup({start: {row: 1, col: 1}, end: {row: 4, col: 1}});
  await session.requestCellShiftAvailability();
  const dialog = getWorkbookCellShiftDialogReadModel(session.snapshot(), "delete");
  expect(dialog.options.map(option => option.id)).toEqual(["left", "up", "entireRow", "entireColumn"]);
  expect(dialog.options.map(option => option.enabled)).toEqual([true, true, true, true]);
  expect(dialog.defaultOptionId).toBe("left");
  const insert = getWorkbookCellShiftDialogReadModel(session.snapshot(), "insert");
  expect(insert.options.map(option => option.id)).toEqual(["right", "down", "entireRow", "entireColumn"]);
  expect(insert.defaultOptionId).toBe("right");
  session.dispose();
});
