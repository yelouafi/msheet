import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw new Error("Public interaction entry must not load the legacy workbook");});
vi.mock("@msheet/session", () => {throw new Error("Public interaction entry must use the current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import * as interaction from "../index";

it("constructs and uses the public controller without legacy entry points", async () => {
  expect("SpreadsheetInteractionController" in interaction).toBe(false);
  const session = createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
  const controller = new interaction.WorkbookInteractionController(session, error => {throw error;});
  try {
    await controller.handleGridKey({key: "4"});
    await controller.handleEditorKey({key: "Enter"}, "cell");
    expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 4});
  } finally {controller.dispose(); session.dispose();}
});
