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
  expect(open).toHaveBeenCalledTimes(1); expect((view.getByRole("button") as HTMLButtonElement).disabled).toBe(true);
  await act(async () => {reject(new Error("bad file"));}); await waitFor(() => expect(view.getByRole("alert")).toBeTruthy());
  open.mockImplementation(async () => {}); fireEvent.change(input, {target: {files: [file]}});
  await waitFor(() => expect((view.getByRole("button") as HTMLButtonElement).disabled).toBe(false));
  expect(open).toHaveBeenCalledTimes(2); expect(view.queryByRole("alert")).toBeNull();
});

it("explains unsupported versions and stale opens instead of treating them as unreadable files", async () => {
  const open = vi.fn(async () => {throw {code: "unsupported-version"};});
  const view = render(<WorkbookOpenButton openFile={open} displayLanguage="en" />);
  const input = view.getByTestId("workbook-open-file"), file = new File(["x"], "Workbook.msheet");
  fireEvent.change(input, {target: {files: [file]}});
  await waitFor(() => expect(view.getByRole("alert").textContent).toBe("This workbook version is not supported."));
  open.mockImplementation(async () => {throw {code: "workbook-changed"};});
  fireEvent.change(input, {target: {files: [file]}});
  await waitFor(() => expect(view.getByRole("alert").textContent).toBe("The workbook changed while the file was opening. Please open it again."));
});

it.each([
  ["en", "filterCalculationDidNotSettle", "The workbook could not be opened because filtering and calculation did not settle."],
  ["fr", "filterCalculationDidNotSettle", "Le classeur n’a pas pu être ouvert car le filtrage et le calcul ne se sont pas stabilisés."],
  ["en", "pivotDependencyCycle", "The workbook could not be opened because a PivotTable calculation contains a dependency cycle."],
  ["fr", "pivotDependencyCycle", "Le classeur n’a pas pu être ouvert car le calcul d’un tableau croisé dynamique contient une dépendance circulaire."],
  ["en", "calculationLimit", "The workbook could not be opened because a calculation limit was exceeded."],
  ["fr", "calculationLimit", "Le classeur n’a pas pu être ouvert car une limite de calcul a été dépassée."],
  ["en", "invalid-compression", "The workbook file has invalid gzip compression."],
  ["fr", "invalid-compression", "La compression gzip du fichier de classeur est invalide."],
  ["en", "too-large", "The workbook file is too large."],
  ["fr", "too-large", "Le fichier du classeur est trop volumineux."],
] as const)("explains %s native %s errors", async (displayLanguage, code, message) => {
  const view = render(<WorkbookOpenButton displayLanguage={displayLanguage} openFile={async () => {throw {code};}} />);
  fireEvent.change(view.getByTestId("workbook-open-file"), {target: {files: [new File(["bad"], "Workbook.msheet")]}});
  await waitFor(() => expect(view.getByRole("alert").textContent).toBe(message));
});
