// @vitest-environment jsdom
import {act, cleanup, render} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Replacement validation feedback must not load the legacy store.");});
import {createWorkbookSession} from "@msheet/session";
import {WorkbookValidationFeedback} from "../WorkbookValidationFeedback";
afterEach(() => {cleanup(); vi.useRealTimers();});
const sheetId = "sheet-1", cell = {row: 0, col: 0}, ranges = [{start: cell, end: cell}];
const write = (input: string) => ({kind: "cells.write" as const, sheetId, writes: [{...cell, input}]});
// Only information notices time out (docs/ui-shell.md, "Shell layout"): validation feedback stays until the session
// clears it (the next command) or the user dismisses it.
it("localizes accepted warnings and keeps each one until the next command or dismissal", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges, allowBlank: true, invalidBehavior: "warn", condition: {kind: "list", source: {kind: "literal", values: ["A"]}}}});
  vi.useFakeTimers();
  const view = render(<WorkbookValidationFeedback session={session} displayLanguage="fr" />);
  await act(async () => {await session.execute(write("B"));});
  expect(view.getByRole("status").textContent).toContain("Cette valeur ne figure pas dans la liste de validation : A.");
  expect(session.snapshot().workbook.cell(sheetId, cell)?.input).toBe("B");
  await act(async () => {vi.advanceTimersByTime(60_000);});
  expect(view.getByRole("status").textContent).toContain("Cette valeur ne figure pas dans la liste de validation : A.");
  await act(async () => {await session.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 5, input: "ok"}]});});
  expect(view.queryByRole("status")).toBeNull();
  await act(async () => {await session.execute(write("C"));});
  expect(view.getByRole("status").textContent).toContain("Cette valeur ne figure pas dans la liste de validation : A.");
  await act(async () => {view.getByRole("button", {name: "Fermer la notification"}).click();});
  expect(view.queryByRole("status")).toBeNull();
  expect(session.snapshot().validationFeedback).toBeNull();
  expect(session.snapshot().workbook.cell(sheetId, cell)?.input).toBe("C");
  view.unmount(); session.dispose();
});
it("shows custom rejection messages, source failures and explicit dismissal", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges, allowBlank: true, invalidBehavior: "reject", condition: {kind: "boolean"}, errorMessage: {title: "Check this cell", message: "Use a checkbox value"}}});
  const view = render(<WorkbookValidationFeedback session={session} displayLanguage="en" />);
  await act(async () => {await session.execute(write("bad"));});
  expect(view.getByRole("alert").textContent).toContain("Check this cellUse a checkbox value");
  await act(async () => {view.getByRole("button", {name: "Dismiss notification"}).click();});
  expect(view.queryByRole("alert")).toBeNull();
  expect(session.snapshot().workbook.cell(sheetId, cell)).toBeUndefined();
  await act(async () => {
    await session.execute({kind: "dataValidation.apply", sheetId, definition: {ranges, allowBlank: true, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "namedRange", name: "Missing"}}}});
    await session.execute(write("bad"));
  });
  expect(view.getByRole("alert").textContent).toContain("The named range no longer exists.");
  view.unmount(); session.dispose();
});

it.each([
  {constraint: "wholeNumber", behavior: "warn", role: "status", message: "This value is not a whole number allowed by the validation rule."},
  {constraint: "customFormula", behavior: "warn", role: "status", message: "This value does not satisfy the custom formula."},
  {constraint: "customFormula", behavior: "reject", role: "alert", message: "Enter a value that satisfies the custom formula."},
] as const)("renders the legacy $constraint $behavior feedback from semantic issues", async ({constraint, behavior, role, message}) => {
  const session = createWorkbookSession({rows: 20, cols: 8}, () => {});
  const view = render(<WorkbookValidationFeedback session={session} displayLanguage="en" />);
  try {
    await act(async () => {
      await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges, allowBlank: true, invalidBehavior: behavior,
        condition: constraint === "wholeNumber" ? {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "literal", value: 0}}
          : {kind: "customFormula", formula: "=FALSE", formulaAnchor: cell},
      }});
      await session.execute(write("-1"));
    });
    expect(view.getByRole(role).textContent).toContain(message);
    expect(session.snapshot().workbook.cell(sheetId, cell)?.input).toBe(behavior === "warn" ? "-1" : undefined);
  } finally {view.unmount(); session.dispose();}
});
