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
  ["en", 1, "Downloaded Report.xlsx (1 compatibility warning)"], ["en", 2, "Downloaded Report.xlsx (2 compatibility warnings)"],
  ["fr", 1, "Fichier téléchargé : Report.xlsx (1 avertissement de compatibilité)"], ["fr", 3, "Fichier téléchargé : Report.xlsx (3 avertissements de compatibilité)"],
] as const)("words the %s download summary for %i warnings with a proper plural and a chevron, not a glyph", (language, count, text) => {
  const diagnostics = Array.from({length: count}, (_, index) => ({code: "tables-and-filters", message: `Item ${index}.`}));
  const view = render(<WorkbookFileWarnings displayLanguage={language} notice={{fileName: "Report.xlsx", operation: "save", diagnostics}} />);
  const summary = view.container.querySelector("summary")!;
  expect(summary.textContent).toBe(text);
  expect(view.container.querySelector("p")).toBeNull();
  expect(summary.textContent).not.toMatch(/[▼▶►▸]|\(s\)/);
  expect(summary.querySelectorAll("svg")).toHaveLength(1);
});

it.each([
  ["en", 1, "1 compatibility warning", "You are editing a copy saved in this browser. The original file “Report.xlsx” is not changed."],
  ["en", 16, "16 compatibility warnings", "You are editing a copy saved in this browser. The original file “Report.xlsx” is not changed."],
  ["fr", 1, "1 avertissement de compatibilité", "Vous modifiez une copie enregistrée dans ce navigateur. Le fichier d’origine « Report.xlsx » n’est pas modifié."],
  ["fr", 16, "16 avertissements de compatibilité", "Vous modifiez une copie enregistrée dans ce navigateur. Le fichier d’origine « Report.xlsx » n’est pas modifié."],
] as const)("starts an opened file's %s row with the browser-copy sentence and gives only the count (%i) in the summary", (language, count, summary, copy) => {
  const diagnostics = Array.from({length: count}, (_, index) => ({code: "tables-and-filters", message: `Item ${index}.`}));
  const view = render(<WorkbookFileWarnings displayLanguage={language} notice={{fileName: "Report.xlsx", operation: "open", diagnostics}} />);
  expect(view.container.querySelector("p")?.textContent).toBe(copy);
  expect(view.container.querySelector("summary")?.textContent).toBe(summary);
  expect(view.getAllByRole("listitem")).toHaveLength(count);
});

it("renders the regional-settings hint alongside the existing import diagnostics", () => {
  const view = render(<WorkbookFileWarnings displayLanguage="en" notice={{fileName: "Regional.xlsx", operation: "open", diagnostics: [
    {code: "formula-result", message: "Cached formula results differ.", sheetName: "Sheet1"},
    {code: "regional-settings-hint", message: "Check the workbook's regional settings."},
  ]}} />);
  expect(view.container.querySelector("summary")?.textContent).toBe("2 compatibility warnings");
  expect(view.getAllByRole("listitem").map(item => item.textContent)).toEqual([
    "Sheet1: Cached formula results differ.", "Check the workbook's regional settings.",
  ]);
});
