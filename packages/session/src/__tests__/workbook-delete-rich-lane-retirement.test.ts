import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {getWorkbookCellShiftReadModel} from "../runtime";
import {createRichDeleteFixture, expectRichDeleteSuccess} from "./helpers/workbook-delete-rich-lane";
it.each(["up", "left"] as const)("moves the original complete rich lane and durable owners %s", async shift => {
  const f = await createRichDeleteFixture(shift), s = f.s;
  try {
    await s.requestCellShiftAvailability();
    expect(getWorkbookCellShiftReadModel(s.snapshot()).options.find(option => option.axis === (shift === "up" ? "row" : "column") && option.operation === "delete")).toMatchObject({enabled: true});
    expect(await s.execute({kind: "session.shiftSelectionCells", axis: shift === "up" ? "row" : "column", operation: "delete"})).toMatchObject({status: "committed"});
    expectRichDeleteSuccess(f); const after = s.snapshot();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(f.before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expectRichDeleteSuccess(f);
  } finally {s.dispose();}
});
