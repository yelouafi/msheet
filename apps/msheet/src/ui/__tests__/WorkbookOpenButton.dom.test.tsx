// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {WorkbookOpenButton} from "../WorkbookOpenButton";
afterEach(cleanup);
it("blocks duplicate opens and permits selecting the same file after failure", async () => {
  let reject!: (error: Error) => void;
  const open = vi.fn(() => new Promise<void>((_, fail) => {reject = fail;}));
  const view = render(<WorkbookOpenButton openFile={open} displayLanguage="en" />), input = view.getByTestId("workbook-open-file");
  const file = new File(["bad"], "Workbook.msheet");
  fireEvent.change(input, {target: {files: [file]}}); fireEvent.change(input, {target: {files: [file]}});
  expect(open).toHaveBeenCalledTimes(1); expect((view.getByRole("button", {name: "Open workbook"}) as HTMLButtonElement).disabled).toBe(true);
  await act(async () => {reject(new Error("bad file"));}); await waitFor(() => expect(view.getByRole("alert")).toBeTruthy());
  open.mockImplementation(async () => {}); fireEvent.change(input, {target: {files: [file]}});
  await waitFor(() => expect((view.getByRole("button", {name: "Open workbook"}) as HTMLButtonElement).disabled).toBe(false));
  expect(open).toHaveBeenCalledTimes(2); expect(view.queryByRole("alert")).toBeNull();
});

it("explains unsupported versions and stale opens instead of treating them as unreadable files", async () => {
  const open = vi.fn(async () => {throw {code: "unsupported-version"};});
  const view = render(<WorkbookOpenButton openFile={open} displayLanguage="en" />);
  const input = view.getByTestId("workbook-open-file"), file = new File(["x"], "Workbook.msheet");
  fireEvent.change(input, {target: {files: [file]}});
  await waitFor(() => expect(view.getByTestId("workbook-message-text").textContent).toBe("Workbook.msheet could not be opened: This workbook version is not supported."));
  open.mockImplementation(async () => {throw {code: "workbook-changed"};});
  fireEvent.change(input, {target: {files: [file]}});
  await waitFor(() => expect(view.getByTestId("workbook-message-text").textContent).toBe("Workbook.msheet could not be opened: The workbook changed while the file was opening. Please open it again."));
});

it.each([
  ["en", "filterCalculationDidNotSettle", "Its filters and formulas keep changing each other’s results (circular filter dependency)."],
  ["fr", "filterCalculationDidNotSettle", "Ses filtres et ses formules modifient sans cesse leurs résultats respectifs (dépendance circulaire des filtres)."],
  ["en", "pivotDependencyCycle", "A PivotTable calculation contains a dependency cycle. Open it in the application that created it and break the cycle."],
  ["fr", "pivotDependencyCycle", "Le calcul d’un tableau croisé dynamique contient une dépendance circulaire. Ouvrez-le dans l’application qui l’a créé et supprimez le cycle."],
  ["en", "calculationLimit", "A calculation limit was exceeded. Open it in the application that created it and simplify its formulas."],
  ["fr", "calculationLimit", "Une limite de calcul a été dépassée. Ouvrez-le dans l’application qui l’a créé et simplifiez ses formules."],
  ["en", "invalid-compression", "The file is damaged or is not an msheet workbook. Try the original or a backup copy."],
  ["fr", "invalid-compression", "Le fichier est endommagé ou n’est pas un classeur msheet. Essayez l’original ou une copie de sauvegarde."],
  ["en", "too-large", "The file exceeds the 64 MB limit. Open a smaller file."],
  ["fr", "too-large", "Le fichier dépasse la limite de 64 Mo. Ouvrez un fichier plus petit."],
] as const)("explains %s native %s errors", async (displayLanguage, code, message) => {
  const view = render(<WorkbookOpenButton displayLanguage={displayLanguage} openFile={async () => {throw {code};}} />);
  fireEvent.change(view.getByTestId("workbook-open-file"), {target: {files: [new File(["bad"], "Workbook.msheet")]}});
  await waitFor(() => expect(view.getByTestId("workbook-message-text").textContent).toBe(displayLanguage === "fr" ? `Workbook.msheet n’a pas pu être ouvert : ${message}` : `Workbook.msheet could not be opened: ${message}`));
  expect(view.getAllByRole("alert")).toHaveLength(1);
  const banner = view.getByRole("alert");
  expect(banner.className).toContain("bg-amber-50");
  expect(banner.className).toContain("items-start justify-between");
  expect(banner.className).not.toContain("flex-wrap");
  fireEvent.click(view.getByRole("button", {name: displayLanguage === "fr" ? "Ignorer" : "Dismiss"}));
  expect(view.queryByRole("alert")).toBeNull();
});
