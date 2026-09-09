// @vitest-environment jsdom
import {act, render} from "@testing-library/react";
import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookValidationFeedback} from "../WorkbookValidationFeedback";

it.each(["warn", "reject"] as const)("shows original %s choices from the proposed range-list batch", async behavior => {
  const session = createWorkbookSession({rows: 6, cols: 6}, () => {}), sheetId = "sheet-1";
  const view = render(<WorkbookValidationFeedback session={session} displayLanguage="en" />);
  try {
    await act(async () => {
      await session.execute({kind: "dataValidation.create", sheetId, definition: {
        ranges: [{start: {row: 0, col: 0}, end: {row: behavior === "warn" ? 1 : 0, col: 0}}], allowBlank: true, invalidBehavior: behavior,
        condition: {kind: "list", source: {kind: "range", sheetId, range: {start: {row: 0, col: 1}, end: {row: 1, col: 1}}}},
      }});
      await session.execute({kind: "cells.write", sheetId, writes: behavior === "warn" ? [
        {row: 0, col: 0, input: "Allowed"}, {row: 1, col: 0, input: "Invalid"},
        {row: 0, col: 1, input: "Allowed"}, {row: 1, col: 1, input: "Other"},
      ] : [{row: 0, col: 0, input: "Invalid"}, {row: 0, col: 1, input: "Allowed"}, {row: 1, col: 1, input: "Other"}]});
    });
    expect(view.getByRole(behavior === "warn" ? "status" : "alert").textContent).toContain(behavior === "warn"
      ? "This value is not in the allowed list: Allowed, Other" : "Choose one of: Allowed, Other");
    expect(session.snapshot().validationFeedback?.issue).toMatchObject({allowedValues: ["Allowed", "Other"], row: behavior === "warn" ? 1 : 0});
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.input).toBe(behavior === "warn" ? "Allowed" : undefined);
  } finally {view.unmount(); session.dispose();}
});
