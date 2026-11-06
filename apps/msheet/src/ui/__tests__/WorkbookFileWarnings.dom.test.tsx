// @vitest-environment jsdom
import {cleanup, render} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {WorkbookFileWarnings} from "../WorkbookFileWarnings";
afterEach(cleanup);
it("shows compatibility details as a notice and clears them after a clean operation", () => {
  const view = render(<WorkbookFileWarnings displayLanguage="en" notice={{fileName: "Report.xlsx", operation: "save",
    diagnostics: [{code: "tables-and-filters", message: "One filter exported.", sheetName: "Sales"}]}} />);
  expect(view.getByRole("note").textContent).toContain("Downloaded Report.xlsx (1 compatibility warning)");
  expect(view.getByText("Sales: One filter exported.")).toBeTruthy(); expect(view.queryByRole("alert")).toBeNull();
  view.rerender(<WorkbookFileWarnings notice={{fileName: "Workbook.msheet", operation: "save", diagnostics: []}} />);
  expect(view.queryByRole("note")).toBeNull();
});
it.each([
  ["en", 1, "(1 compatibility warning)"], ["en", 2, "(2 compatibility warnings)"],
  ["fr", 1, "(1 avertissement de compatibilité)"], ["fr", 3, "(3 avertissements de compatibilité)"],
] as const)("words the %s summary for %i warnings with a proper plural and a chevron, not a glyph", (language, count, text) => {
  const diagnostics = Array.from({length: count}, (_, index) => ({code: "tables-and-filters", message: `Item ${index}.`}));
  const view = render(<WorkbookFileWarnings displayLanguage={language} notice={{fileName: "Report.xlsx", operation: "open", diagnostics}} />);
  const summary = view.container.querySelector("summary")!;
  expect(summary.textContent).toContain(`Report.xlsx ${text}`);
  expect(summary.textContent).not.toMatch(/[▼▶►▸]|\(s\)/);
  expect(summary.querySelectorAll("svg")).toHaveLength(1);
});

it("renders the regional-settings hint alongside the existing import diagnostics", () => {
  const view = render(<WorkbookFileWarnings displayLanguage="en" notice={{fileName: "Regional.xlsx", operation: "open", diagnostics: [
    {code: "formula-result", message: "Cached formula results differ.", sheetName: "Sheet1"},
    {code: "regional-settings-hint", message: "Check the workbook's regional settings."},
  ]}} />);
  expect(view.getByRole("note").textContent).toContain("Opened Regional.xlsx (2 compatibility warnings)");
  expect(view.getAllByRole("listitem").map(item => item.textContent)).toEqual([
    "Sheet1: Cached formula results differ.", "Check the workbook's regional settings.",
  ]);
});
