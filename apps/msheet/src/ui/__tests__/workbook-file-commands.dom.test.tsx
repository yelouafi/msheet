// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {useWorkbookOpenFile, useWorkbookSaveCopy} from "../workbook-file-commands";
import {WorkbookMessageArea} from "../WorkbookMessageArea";
import type {DisplayLanguageSetting} from "../display-language";
afterEach(cleanup);

/** A menu item stand-in: the File menu entries run these host commands and show their availability; failures go to the message area. */
function WorkbookOpenButton({openFile, displayLanguage}: {openFile: (file: File) => Promise<void>; displayLanguage?: DisplayLanguageSetting}) {
  const command = useWorkbookOpenFile({openFile, displayLanguage});
  return <><button type="button" disabled={!command.enabled} onClick={command.run}>Open workbook</button>{command.view}
    <WorkbookMessageArea items={command.notice ? [command.notice] : []} displayLanguage={displayLanguage} /></>;
}
function WorkbookSaveCopyButton({saveCopy}: {saveCopy: () => Promise<void>}) {
  const command = useWorkbookSaveCopy({saveCopy, displayLanguage: "en"});
  return <><button type="button" disabled={!command.enabled} onClick={command.run}>Save a copy</button>{command.view}
    <WorkbookMessageArea items={command.notice ? [command.notice] : []} displayLanguage="en" /></>;
}
it("prevents duplicate downloads and permits retry after failure", async () => {
  let reject!: (error: Error) => void;
  const save = vi.fn(() => new Promise<void>((_, fail) => {reject = fail;}));
  const view = render(<WorkbookSaveCopyButton saveCopy={save} />);
  const button = view.getByRole("button", {name: "Save a copy"}); fireEvent.click(button); fireEvent.click(button); expect(save).toHaveBeenCalledTimes(1);
  await act(async () => {reject(new Error("blocked"));}); await waitFor(() => expect(view.getByRole("alert").textContent).toBe("Could not save a copy. Please try again."));
  save.mockImplementation(async () => {}); fireEvent.click(button); await waitFor(() => expect((button as HTMLButtonElement).disabled).toBe(false));
  expect(view.queryByRole("alert")).toBeNull(); expect(save).toHaveBeenCalledTimes(2);
});
it("opens the file picker synchronously from the command and not while an open is pending", async () => {
  let resolve!: () => void;
  const open = vi.fn(() => new Promise<void>(done => {resolve = done;}));
  const view = render(<WorkbookOpenButton openFile={open} displayLanguage="en" />), input = view.getByTestId("workbook-open-file");
  const pick = vi.spyOn(input, "click").mockImplementation(() => {});
  fireEvent.click(view.getByRole("button", {name: "Open workbook"}));
  expect(pick).toHaveBeenCalledTimes(1);
  fireEvent.change(input, {target: {files: [new File(["x"], "Workbook.msheet")]}});
  await waitFor(() => expect((view.getByRole("button", {name: "Open workbook"}) as HTMLButtonElement).disabled).toBe(true));
  fireEvent.click(view.getByRole("button", {name: "Open workbook"}));
  expect(pick).toHaveBeenCalledTimes(1);
  await act(async () => {resolve();});
  await waitFor(() => expect((view.getByRole("button", {name: "Open workbook"}) as HTMLButtonElement).disabled).toBe(false));
});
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
  await waitFor(() => expect(view.getByTestId("workbook-message-text").textContent).toBe("Workbook.msheet could not be opened: this workbook version is not supported."));
  open.mockImplementation(async () => {throw {code: "workbook-changed"};});
  fireEvent.change(input, {target: {files: [file]}});
  await waitFor(() => expect(view.getByTestId("workbook-message-text").textContent).toBe("Workbook.msheet could not be opened: the workbook changed while the file was opening. Please open it again."));
});

it.each([
  ["en", "pivotDependencyCycle", "a PivotTable calculation contains a dependency cycle. Open it in the application that created it and break the cycle."],
  ["fr", "pivotDependencyCycle", "le calcul d’un tableau croisé dynamique contient une dépendance circulaire. Ouvrez-le dans l’application qui l’a créé et supprimez le cycle."],
  ["en", "calculationLimit", "a calculation limit was exceeded. Open it in the application that created it and simplify its formulas."],
  ["fr", "calculationLimit", "une limite de calcul a été dépassée. Ouvrez-le dans l’application qui l’a créé et simplifiez ses formules."],
  ["en", "invalid-compression", "the file is damaged or is not an msheet workbook. Try the original or a backup copy."],
  ["fr", "invalid-compression", "le fichier est endommagé ou n’est pas un classeur msheet. Essayez l’original ou une copie de sauvegarde."],
  ["en", "too-large", "the file exceeds the 64 MB limit. Open a smaller file."],
  ["fr", "too-large", "le fichier dépasse la limite de 64 Mo. Ouvrez un fichier plus petit."],
  ["en", "invalid-json", "the file is not valid JSON."],
  ["fr", "invalid-json", "le fichier ne contient pas de JSON valide."],
  ["en", "invalid-envelope", "the file is not an msheet workbook."],
  ["fr", "invalid-envelope", "le fichier n’est pas un classeur msheet."],
  ["en", "invalid-document", "the workbook data is incomplete or invalid."],
  ["fr", "invalid-document", "les données du classeur sont incomplètes ou non valides."],
  ["en", "unsupported-version", "this workbook version is not supported."],
  ["fr", "unsupported-version", "cette version du classeur n’est pas prise en charge."],
  ["en", "workbook-changed", "the workbook changed while the file was opening. Please open it again."],
  ["fr", "workbook-changed", "le classeur a changé pendant l’ouverture du fichier. Ouvrez-le à nouveau."],
  ["en", "invalid-file", "the file is not a valid XLSX workbook."],
  ["fr", "invalid-file", "le fichier n’est pas un classeur XLSX valide."],
  ["en", "empty-workbook", "the XLSX file does not contain a worksheet."],
  ["fr", "empty-workbook", "le fichier XLSX ne contient aucune feuille."],
  ["en", "unknown", "the file could not be read."],
  ["fr", "unknown", "impossible de lire le fichier."],
] as const)("explains %s file %s errors", async (displayLanguage, code, message) => {
  const view = render(<WorkbookOpenButton displayLanguage={displayLanguage} openFile={async () => {throw {code};}} />);
  fireEvent.change(view.getByTestId("workbook-open-file"), {target: {files: [new File(["bad"], "Workbook.msheet")]}});
  await waitFor(() => expect(view.getByTestId("workbook-message-text").textContent).toBe(displayLanguage === "fr" ? `Workbook.msheet n’a pas pu être ouvert : ${message}` : `Workbook.msheet could not be opened: ${message}`));
  expect(view.getAllByRole("alert")).toHaveLength(1);
  const banner = view.getByRole("alert");
  // An open refusal is an error notice in the message area (docs/ui-shell.md, "Shell layout").
  expect(banner.className).toContain("bg-danger-subtle");
  expect(view.getByTestId("workbook-message-area").dataset.tier).toBe("error");
  expect(banner.className).toContain("items-start justify-between");
  expect(banner.className).not.toContain("flex-wrap");
  fireEvent.click(view.getByRole("button", {name: displayLanguage === "fr" ? "Ignorer" : "Dismiss"}));
  expect(view.queryByRole("alert")).toBeNull();
});

function OpenWithImport({openFile, importDelimitedText}: {openFile: (file: File) => Promise<void>; importDelimitedText?: (file: File) => Promise<boolean>}) {
  const command = useWorkbookOpenFile({openFile, importDelimitedText, displayLanguage: "en"});
  return <>{command.view}</>;
}
it("hands CSV/TSV files picked through Open to the delimited-text import and opens workbooks itself", async () => {
  const opened: string[] = [], imported: string[] = [];
  const view = render(<OpenWithImport openFile={async file => {opened.push(file.name);}} importDelimitedText={async file => {imported.push(file.name); return true;}} />);
  const input = view.getByTestId("workbook-open-file") as HTMLInputElement;
  expect(input.accept).toBe(".msheet,.xlsx,.csv,.tsv,text/csv,text/tab-separated-values");
  for (const file of [new File(["a"], "a.CSV"), new File(["b"], "b.tsv"), new File(["c"], "c", {type: "text/csv"}),
    new File(["d"], "d", {type: "text/tab-separated-values"}), new File(["e"], "e.xlsx"), new File(["f"], "f.msheet")]) {
    fireEvent.change(input, {target: {files: [file]}});
    await act(async () => {});
  }
  expect(imported).toEqual(["a.CSV", "b.tsv", "c", "d"]);
  expect(opened).toEqual(["e.xlsx", "f.msheet"]);
  cleanup();
  // Without an import handler, Open offers workbooks only.
  const plain = render(<OpenWithImport openFile={async file => {opened.push(file.name);}} />);
  expect((plain.getByTestId("workbook-open-file") as HTMLInputElement).accept).toBe(".msheet,.xlsx");
});
