// @vitest-environment jsdom
// The Version history dialog with fake controls: listing (en, fr), the Current badge, the empty state, confirmations
// for Restore and Delete, Open as copy, and each failure shown with the workbook unchanged.
import {cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {WorkbookVersionHistoryDialog, type WorkbookVersionHistoryControls} from "../WorkbookVersionHistoryDialog";
import {WorkbookLibraryConflict, type WorkbookVersionKey, type WorkbookVersionRecord} from "../../browser-persistence/workbook-library";
import {WorkbookLibrarySaveError, WorkbookRestoreError} from "../../browser-persistence/workbook-library-host";
afterEach(() => {cleanup(); vi.restoreAllMocks();});

const text = (element: Element) => element.textContent!.replace(/\s/g, " ");
const record = (version: number, kind: WorkbookVersionRecord["kind"], savedAt: number, size: number): WorkbookVersionRecord =>
  ({key: ["w", savedAt, `v${version}`], savedAt, version, kind, size});
const JAN_5 = new Date(2026, 0, 5, 14, 30, 45).getTime(), MAR_9 = new Date(2026, 2, 9, 9, 5, 7).getTime(), MAR_10 = new Date(2026, 2, 10, 18, 0, 0).getTime();
/** Controls over a mutable list; each action is recorded with its arguments. */
function controls(versions: WorkbookVersionRecord[], overrides: Partial<WorkbookVersionHistoryControls> = {}) {
  const calls: unknown[][] = [];
  const history: WorkbookVersionHistoryControls = {currentVersion: 7, workbookName: "Budget", list: async () => [...versions],
    restore: async (key, savedAt) => {calls.push(["restore", key, savedAt]);},
    openAsCopy: async (key, name) => {calls.push(["openAsCopy", key, name]);},
    remove: async key => {calls.push(["remove", key]); versions.splice(versions.findIndex(version => version.key === key), 1);},
    ...overrides};
  return {history, calls};
}
const rows = (view: ReturnType<typeof render>) => view.getAllByTestId("version-history-row");
const cells = (row: HTMLElement) => [...row.querySelectorAll("td")].slice(0, 3).map(text);
const confirmation = (view: ReturnType<typeof render>) => view.getByTestId("version-history-confirmation");
const headers = (view: ReturnType<typeof render>) => view.getAllByRole("columnheader").map(text);

it("lists versions newest first with their time, kind and size, and marks the current one", async () => {
  const {history} = controls([record(7, "manual", MAR_10, 12_300), record(5, "auto", MAR_9, 2_000), record(3, "before-restore", JAN_5, 1_500_000)]);
  const view = render(<WorkbookVersionHistoryDialog history={history} displayLanguage="en" onClose={() => {}} />);
  expect(view.getByRole("dialog", {name: "Version history"})).toBeTruthy();
  await waitFor(() => expect(rows(view)).toHaveLength(3));
  expect(headers(view)).toEqual(["Date", "Kind", "Size", "Actions"]);
  expect(rows(view).map(cells)).toEqual([
    ["Mar 10, 2026, 6:00:00 PMCurrent", "Manual save", "12.3 kB"],
    ["Mar 9, 2026, 9:05:07 AM", "Autosave", "2.0 kB"],
    ["Jan 5, 2026, 2:30:45 PM", "Before restore", "1.5 MB"],
  ]);
  expect(within(rows(view)[1]).getAllByRole("button").map(button => button.getAttribute("aria-label") ?? button.textContent))
    .toEqual(["Restore", "Open as copy", "Delete the version from Mar 9, 2026, 9:05:07 AM"]);
  const restore = rows(view).map(row => within(row).getByRole("button", {name: "Restore"}) as HTMLButtonElement);
  expect(restore.map(button => [button.disabled, button.title])).toEqual([[true, "This is the version you have open."], [false, ""], [false, ""]]);
});

it("words the list in French", async () => {
  const {history} = controls([record(7, "auto", MAR_9, 2_000), record(3, "before-restore", JAN_5, 12_300)]);
  const view = render(<WorkbookVersionHistoryDialog history={history} displayLanguage="fr" onClose={() => {}} />);
  await waitFor(() => expect(rows(view)).toHaveLength(2));
  expect(view.getByRole("dialog", {name: "Historique des versions"})).toBeTruthy();
  expect(headers(view)).toEqual(["Date", "Type", "Taille", "Actions"]);
  expect(rows(view).map(cells)).toEqual([["9 mars 2026, 09:05:07Actuel", "Enregistrement automatique", "2,0 ko"], ["5 janv. 2026, 14:30:45", "Avant restauration", "12,3 ko"]]);
  expect(within(rows(view)[0]).getByRole("button", {name: "Restaurer"}).title).toBe("C’est la version ouverte.");
  fireEvent.click(within(rows(view)[1]).getByRole("button", {name: "Restaurer"}));
  expect(text(within(confirmation(view)).getByText(/^Restaurer la version/))).toBe("Restaurer la version du 5 janv. 2026, 14:30:45 ? Le contenu actuel reste "
    + "dans l’historique des versions, vous pourrez y revenir. Ctrl+Z n’annulera pas cette restauration.");
  expect(within(rows(view)[1]).getAllByRole("button").map(button => button.getAttribute("aria-label") ?? button.textContent))
    .toEqual(["Restaurer", "Ouvrir une copie", "Supprimer la version du 5 janv. 2026, 14:30:45"]);
});

it("explains when versions are created when there are none", async () => {
  const view = render(<WorkbookVersionHistoryDialog history={controls([]).history} displayLanguage="en" onClose={() => {}} />);
  expect(text(await view.findByTestId("version-history-empty")))
    .toBe("No versions yet. A version is kept when you save, every 10 minutes while you edit, and before a restore.");
  expect(view.queryByTestId("version-history-table")).toBeNull();
});

it("restores only after the confirmation, which keeps the row shown and highlighted; Cancel and Escape return focus to Restore", async () => {
  const {history, calls} = controls([record(7, "manual", MAR_10, 1), record(5, "auto", MAR_9, 1)]);
  const view = render(<WorkbookVersionHistoryDialog history={history} displayLanguage="en" onClose={() => {}} />);
  await waitFor(() => expect(rows(view)).toHaveLength(2));
  const trigger = within(rows(view)[1]).getByRole("button", {name: "Restore"});
  fireEvent.click(trigger);
  expect(text(within(confirmation(view)).getByText(/^Restore the version/)))
    .toBe("Restore the version from Mar 9, 2026, 9:05:07 AM? Your current content stays in Version history, so you can go back to it. Ctrl+Z won’t undo this.");
  expect(rows(view).map(row => row.dataset.confirming ?? "")).toEqual(["", "true"]);
  expect(cells(rows(view)[1])).toEqual(["Mar 9, 2026, 9:05:07 AM", "Autosave", "0.0 kB"]);
  expect(document.activeElement).toBe(within(confirmation(view)).getByRole("button", {name: "Cancel"}));
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(view.queryByTestId("version-history-confirmation")).toBeNull();
  expect(document.activeElement).toBe(within(rows(view)[1]).getByRole("button", {name: "Restore"}));
  expect(view.getByRole("dialog")).toBeTruthy();
  fireEvent.click(within(rows(view)[1]).getByRole("button", {name: "Restore"}));
  fireEvent.click(within(confirmation(view)).getByRole("button", {name: "Cancel"}));
  expect(document.activeElement).toBe(within(rows(view)[1]).getByRole("button", {name: "Restore"}));
  fireEvent.click(within(rows(view)[1]).getByRole("button", {name: "Restore"}));
  fireEvent.click(within(confirmation(view)).getByRole("button", {name: "Restore"}));
  await waitFor(() => expect(calls).toHaveLength(1));
  expect(calls[0][0]).toBe("restore");
  expect(calls[0][1]).toEqual(["w", MAR_9, "v5"]);
  expect((calls[0][2] as string).replace(/\s/g, " ")).toBe("Mar 9, 2026, 9:05:07 AM");
});

it("deletes a version after its confirmation and lists the rest", async () => {
  const versions = [record(7, "manual", MAR_10, 1), record(5, "auto", MAR_9, 1)];
  const {history, calls} = controls(versions);
  const view = render(<WorkbookVersionHistoryDialog history={history} displayLanguage="en" onClose={() => {}} />);
  await waitFor(() => expect(rows(view)).toHaveLength(2));
  const trigger = () => within(rows(view)[1]).getByRole("button", {name: "Delete the version from Mar 9, 2026, 9:05:07 AM"});
  fireEvent.click(trigger());
  expect(text(within(confirmation(view)).getByText(/^Delete the version/))).toBe("Delete the version from Mar 9, 2026, 9:05:07 AM? This cannot be undone.");
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(document.activeElement).toBe(trigger());
  fireEvent.click(trigger());
  fireEvent.click(within(confirmation(view)).getByRole("button", {name: "Delete"}));
  await waitFor(() => expect(rows(view)).toHaveLength(1));
  expect(calls).toEqual([["remove", ["w", MAR_9, "v5"]]]);
  expect(cells(rows(view)[0])[1]).toBe("Manual save");
});

it("opens a version as a copy named after the workbook and the version's time", async () => {
  const {history, calls} = controls([record(7, "manual", MAR_10, 1), record(5, "auto", MAR_9, 1)]);
  const view = render(<WorkbookVersionHistoryDialog history={history} displayLanguage="en" onClose={() => {}} />);
  await waitFor(() => expect(rows(view)).toHaveLength(2));
  fireEvent.click(within(rows(view)[1]).getByRole("button", {name: "Open as copy"}));
  await waitFor(() => expect(calls).toHaveLength(1));
  expect([calls[0][0], calls[0][1], (calls[0][2] as string).replace(/\s/g, " ")]).toEqual(["openAsCopy", ["w", MAR_9, "v5"], "Budget (Mar 9, 2026, 9:05 AM)"]);
});

it.each([
  {name: "a conflict", failure: new WorkbookLibraryConflict(), message: "This workbook was changed or deleted in another tab, so nothing was restored."},
  {name: "a failed save", failure: new WorkbookLibrarySaveError(), message: "Could not save this workbook. Retry saving or download a copy before switching."},
  {name: "a damaged version", failure: new WorkbookRestoreError("unopenable", new Error("bad")), message: "This version cannot be opened; it may be damaged. The workbook was not changed."},
  {name: "a version that could not be kept", failure: new WorkbookRestoreError("keep", new Error("quota")),
    message: "The current content could not be kept as a version (browser storage may be full), so nothing was restored."},
  {name: "a sheet named like the workbook", failure: new WorkbookRestoreError("nameConflict", new Error("conflict"), "Data"),
    message: "The version has a sheet named “Data”, which is also the workbook name. Rename the workbook, then try again."},
])("shows $name as an error in the dialog and keeps the list", async ({failure, message}) => {
  const {history} = controls([record(7, "manual", MAR_10, 1), record(5, "auto", MAR_9, 1)], {restore: async (_key: WorkbookVersionKey) => {throw failure;}});
  const view = render(<WorkbookVersionHistoryDialog history={history} displayLanguage="en" onClose={() => {}} />);
  await waitFor(() => expect(rows(view)).toHaveLength(2));
  fireEvent.click(within(rows(view)[1]).getByRole("button", {name: "Restore"}));
  fireEvent.click(within(confirmation(view)).getByRole("button", {name: "Restore"}));
  expect(text(await view.findByRole("alert"))).toBe(message);
  expect(rows(view)).toHaveLength(2);
  expect(view.queryByTestId("version-history-confirmation")).toBeNull();
});

it("shows a failed refresh after Delete and leaves the stale rows without actions", async () => {
  const versions = [record(7, "manual", MAR_10, 1), record(5, "auto", MAR_9, 1)];
  let reads = 0;
  const {history} = controls(versions, {list: async () => {if (reads++) throw new Error("Storage read failed."); return [...versions];}});
  const view = render(<WorkbookVersionHistoryDialog history={history} displayLanguage="en" onClose={() => {}} />);
  await waitFor(() => expect(rows(view)).toHaveLength(2));
  fireEvent.click(within(rows(view)[1]).getByRole("button", {name: /^Delete the version from/}));
  fireEvent.click(within(confirmation(view)).getByRole("button", {name: "Delete"}));
  expect(text(await view.findByRole("alert"))).toBe("The list of versions could not be read again. Close and reopen Version history.");
  expect(versions).toHaveLength(1);
  const actions = rows(view).flatMap(row => within(row).getAllByRole("button") as HTMLButtonElement[]);
  expect(actions).toHaveLength(rows(view).length * 3);
  expect(actions.filter(button => !button.disabled)).toEqual([]);
});
