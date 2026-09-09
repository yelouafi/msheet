// @vitest-environment jsdom
import {cleanup, render} from "@testing-library/react";
import {afterEach, expect, it} from "vitest";
import {WorkbookFileWarnings} from "../WorkbookFileWarnings";
afterEach(cleanup);
it("shows compatibility details as a notice and clears them after a clean operation", () => {
  const view = render(<WorkbookFileWarnings displayLanguage="en" notice={{fileName: "Report.xlsx", operation: "save",
    diagnostics: [{code: "tables-and-filters", message: "One filter exported.", sheetName: "Sales"}]}} />);
  expect(view.getByRole("note").textContent).toContain("Downloaded Report.xlsx (1 compatibility warning(s))");
  expect(view.getByText("Sales: One filter exported.")).toBeTruthy(); expect(view.queryByRole("alert")).toBeNull();
  view.rerender(<WorkbookFileWarnings notice={{fileName: "Workbook.msheet", operation: "save", diagnostics: []}} />);
  expect(view.queryByRole("note")).toBeNull();
});
