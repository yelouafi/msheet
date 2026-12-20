// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {useState} from "react";
import {afterEach, expect, it} from "vitest";
import {WorkbookLibraryDialog, type WorkbookLibraryControls} from "../WorkbookLibraryDialog";
import type {WorkbookLibraryEntry} from "../../browser-persistence/workbook-library";
import {WorkbookLibrarySaveError} from "../../browser-persistence/workbook-library-host";
afterEach(cleanup);

const library: WorkbookLibraryControls = {activeId: "active", list: async () => [], open: async () => {}, rename: async () => {},
  duplicate: async () => {}, remove: async () => {}, download: async () => {}, reloadSaved: async () => {}, saveAsNew: async () => {}};

function Host({onNewWorkbook}: {onNewWorkbook(): Promise<void>}) {
  const [open, setOpen] = useState(false), [closes, setCloses] = useState(0);
  return <>
    <button type="button" onClick={() => setOpen(true)}>Workbooks</button>
    <output data-testid="closes">{closes}</output>
    {open ? <WorkbookLibraryDialog library={library} displayLanguage="en" onImport={() => {}} onNewWorkbook={onNewWorkbook}
      onClose={() => {setCloses(count => count + 1); setOpen(false);}} /> : null}
  </>;
}

it("stays open with focus inside while an action runs, then closes on Escape and returns focus to its opener", async () => {
  let settle!: () => void;
  const view = render(<Host onNewWorkbook={() => new Promise<void>(resolve => {settle = resolve;})} />);
  const opener = view.getByRole("button", {name: "Workbooks"});
  opener.focus(); fireEvent.click(opener);
  const dialog = view.getByRole("dialog", {name: "Workbooks"});
  const create = view.getByRole("button", {name: "New workbook"}) as HTMLButtonElement;
  await waitFor(() => expect(create.disabled).toBe(false));
  await waitFor(() => expect(document.activeElement).toBe(view.getByRole("searchbox", {name: "Search workbooks"})));
  fireEvent.click(create);
  expect(dialog.getAttribute("aria-busy")).toBe("true");
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  await act(async () => {await new Promise(resolve => requestAnimationFrame(resolve));});
  expect(view.getAllByRole("dialog")).toHaveLength(1);
  expect(view.getByTestId("closes").textContent).toBe("0");
  expect(dialog.contains(document.activeElement)).toBe(true);
  await act(async () => {settle();});
  await waitFor(() => expect((view.getByRole("button", {name: "Close"}) as HTMLButtonElement).disabled).toBe(false));
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(view.queryAllByRole("dialog")).toHaveLength(0);
  expect(view.getByTestId("closes").textContent).toBe("1");
  await waitFor(() => expect(document.activeElement).toBe(opener));
});

const at = (...parts: [number, number, number, number, number]) => new Date(...parts).getTime();
const entry = (id: string, overrides: Partial<WorkbookLibraryEntry>): WorkbookLibraryEntry =>
  ({id, name: null, fileName: null, source: null, size: null, createdAt: 0, updatedAt: 0, version: 1, ...overrides});
/** Newest first, as the repository lists them. */
const sample = () => [
  entry("budget", {name: "Budget", fileName: "Budget.xlsx", source: {name: "Budget 2025.XLSX", size: 9000, lastModified: 1}, size: 12_300, updatedAt: at(2026, 2, 5, 14, 30)}),
  entry("plan", {fileName: "Plan.msheet", size: 1_500_000, updatedAt: at(2026, 0, 2, 9, 5)}),
  entry("scratch", {name: "Scratch", updatedAt: at(2025, 11, 31, 23, 59)}),
];

interface Calls {open: string[]; rename: [string, string][]; duplicate: [string, string][]; remove: string[]; download: string[]; reloadSaved: number}
/** An in-memory library: rename and remove change what the next list returns. */
function memoryLibrary(initial: WorkbookLibraryEntry[], activeId = "budget", overrides: Partial<WorkbookLibraryControls> = {}) {
  let entries = initial;
  const calls: Calls = {open: [], rename: [], duplicate: [], remove: [], download: [], reloadSaved: 0};
  const controls: WorkbookLibraryControls = {
    activeId, list: async () => entries,
    open: async id => {calls.open.push(id);},
    rename: async (id, name) => {calls.rename.push([id, name]); entries = entries.map(item => item.id === id ? {...item, name} : item);},
    duplicate: async (id, name) => {calls.duplicate.push([id, name]);},
    remove: async id => {calls.remove.push(id); entries = entries.filter(item => item.id !== id);},
    download: async id => {calls.download.push(id);},
    reloadSaved: async () => {calls.reloadSaved++;}, saveAsNew: async () => {},
    ...overrides,
  };
  return {controls, calls};
}

async function mount(controls: WorkbookLibraryControls, displayLanguage: "en" | "fr" = "en", onRetrySave?: () => void) {
  let closes = 0;
  const view = render(<WorkbookLibraryDialog library={controls} displayLanguage={displayLanguage} onImport={() => {}} onNewWorkbook={() => {}}
    onRetrySave={onRetrySave} onClose={() => {closes++;}} />);
  await waitFor(() => expect(view.queryAllByTestId("library-entry").length).toBeGreaterThan(0));
  return {view, closes: () => closes};
}
const rows = (view: ReturnType<typeof render>) => view.getAllByTestId("library-entry");
const rowIds = (view: ReturnType<typeof render>) => rows(view).map(row => row.getAttribute("data-workbook-id"));
const cells = (row: HTMLElement) => Array.from(row.querySelectorAll("td")).map(cell => cell.textContent);
const row = (view: ReturnType<typeof render>, id: string) => rows(view).find(item => item.getAttribute("data-workbook-id") === id)!;
const nameOf = (item: HTMLElement) => item.querySelector('[data-testid="library-entry-name"]')?.textContent;
const header = (view: ReturnType<typeof render>, name: string) => view.getAllByRole("columnheader").find(cell => cell.textContent === name)!;

it.each([
  ["en", ["Name", "Source", "Last saved", "Size", "Actions"], [
    ["BudgetCurrentBudget 2025.XLSX", "Excel file", "Mar 5, 2026, 2:30 PM", "12.3 kB", "Open"],
    ["Plan", "msheet file", "Jan 2, 2026, 9:05 AM", "1.5 MB", "Open"],
    ["Scratch", "Created here", "Dec 31, 2025, 11:59 PM", "—", "Open"]]],
  ["fr", ["Nom", "Source", "Enregistré le", "Taille", "Actions"], [
    ["BudgetActuelBudget 2025.XLSX", "Fichier Excel", "5 mars 2026, 14:30", "12,3 ko", "Ouvrir"],
    ["Plan", "Fichier msheet", "2 janv. 2026, 09:05", "1,5 Mo", "Ouvrir"],
    ["Scratch", "Créé ici", "31 déc. 2025, 23:59", "—", "Ouvrir"]]],
] as const)("lists workbooks as a table with source, last saved and stored size in %s", async (language, headers, expected) => {
  const {view} = await mount(memoryLibrary(sample()).controls, language);
  const table = view.getByRole("table", {name: language === "en" ? "Workbooks" : "Classeurs"});
  expect(within(table).getAllByRole("columnheader").map(cell => cell.textContent)).toEqual(headers);
  expect(rows(view)).toHaveLength(3);
  expect(rows(view).map(cells)).toEqual(expected);
  const badges = rows(view).map(item => item.querySelectorAll("td")[1].firstElementChild!);
  expect(badges.map(badge => badge.getAttribute("title"))).toEqual(["Budget 2025.XLSX", "Plan.msheet", null]);
  expect(view.getByRole("button", {name: language === "en" ? "Open…" : "Ouvrir…"})).toBeTruthy();
});

it("names an msheet source by its original file even when the saved file name differs, and an unknown extension as created here", async () => {
  const {view} = await mount(memoryLibrary([
    entry("a", {name: "A", fileName: "A.xlsx", source: {name: "A.MSHEET", size: 1, lastModified: 1}, updatedAt: 2}),
    entry("b", {name: "B", fileName: "B.csv", updatedAt: 1}),
  ], "none").controls);
  expect(rows(view).map(item => cells(item)[1])).toEqual(["msheet file", "Created here"]);
  expect(rows(view).map(item => item.querySelectorAll("td")[1].firstElementChild!.getAttribute("title"))).toEqual(["A.MSHEET", "B.csv"]);
});

it("filters by label and by original file name, counts matches, shows an empty state, and Escape clears before it closes", async () => {
  const {view, closes} = await mount(memoryLibrary(sample()).controls);
  const search = view.getByRole("searchbox", {name: "Search workbooks"}) as HTMLInputElement;
  await waitFor(() => expect(document.activeElement).toBe(search));
  expect(view.queryByRole("status")).toBeNull();
  fireEvent.change(search, {target: {value: "PLA"}});
  expect(rowIds(view)).toEqual(["plan"]);
  expect(view.getByRole("status").textContent).toBe("1 of 3");
  fireEvent.change(search, {target: {value: "2025"}});
  expect(rowIds(view)).toEqual(["budget"]);
  // "s" matches Budget only by its original file name, Plan by its saved file name and Scratch by its label.
  fireEvent.change(search, {target: {value: "s"}});
  expect(rowIds(view)).toEqual(["budget", "plan", "scratch"]);
  expect(view.getByRole("status").textContent).toBe("3 of 3");
  fireEvent.change(search, {target: {value: "zzz"}});
  expect(view.queryAllByTestId("library-entry")).toHaveLength(0);
  expect(view.queryByRole("table")).toBeNull();
  expect(view.getByRole("status").textContent).toBe("No workbook matches “zzz”.");
  fireEvent.keyDown(search, {key: "Escape"});
  expect(search.value).toBe("");
  expect(view.getAllByRole("dialog")).toHaveLength(1);
  expect(closes()).toBe(0);
  expect(rowIds(view)).toEqual(["budget", "plan", "scratch"]);
  expect(view.queryByRole("status")).toBeNull();
  fireEvent.keyDown(search, {key: "Escape"});
  expect(closes()).toBe(1);
});

it("sorts by last saved (newest first by default) and by name, toggling direction and aria-sort", async () => {
  const {view} = await mount(memoryLibrary(sample(), "plan").controls);
  const name = header(view, "Name"), updated = header(view, "Last saved");
  expect(updated.getAttribute("aria-sort")).toBe("descending");
  expect(name.hasAttribute("aria-sort")).toBe(false);
  expect(rowIds(view)).toEqual(["budget", "plan", "scratch"]);
  fireEvent.click(within(updated).getByRole("button"));
  expect(updated.getAttribute("aria-sort")).toBe("ascending");
  expect(rowIds(view)).toEqual(["scratch", "plan", "budget"]);
  fireEvent.click(within(name).getByRole("button"));
  expect(name.getAttribute("aria-sort")).toBe("ascending");
  expect(updated.hasAttribute("aria-sort")).toBe(false);
  // The current workbook ("plan") is not pinned.
  expect(rowIds(view)).toEqual(["budget", "plan", "scratch"]);
  fireEvent.click(within(name).getByRole("button"));
  expect(name.getAttribute("aria-sort")).toBe("descending");
  expect(rowIds(view)).toEqual(["scratch", "plan", "budget"]);
  fireEvent.click(within(updated).getByRole("button"));
  expect(updated.getAttribute("aria-sort")).toBe("descending");
  expect(rowIds(view)).toEqual(["budget", "plan", "scratch"]);
});

it("sorts names with French collation (accents and case) and keeps equal names in listed order both ways", async () => {
  const names = ["Zoé", "zoe", "Éclair", "eclair", "école", "Abc", "abc", "Zebra", "Même", "Même"];
  const {view} = await mount(memoryLibrary(names.map((name, index) => entry(`id-${index}`, {name, updatedAt: 100 - index})), "none").controls, "fr");
  fireEvent.click(within(header(view, "Nom")).getByRole("button"));
  expect(rows(view)).toHaveLength(10);
  expect(rows(view).map(item => cells(item)[0])).toEqual(["abc", "Abc", "eclair", "Éclair", "école", "Même", "Même", "Zebra", "zoe", "Zoé"]);
  expect(rowIds(view).slice(5, 7)).toEqual(["id-8", "id-9"]);
  fireEvent.click(within(header(view, "Nom")).getByRole("button"));
  expect(rows(view).map(item => cells(item)[0])).toEqual(["Zoé", "zoe", "Zebra", "Même", "Même", "école", "Éclair", "eclair", "Abc", "abc"]);
  expect(rowIds(view).slice(3, 5)).toEqual(["id-8", "id-9"]);
});

it("opens a row by its Open button, a double click or Enter on the focused row, but never the current workbook", async () => {
  const {controls, calls} = memoryLibrary(sample());
  const {view} = await mount(controls);
  expect((within(row(view, "budget")).getByRole("button", {name: "Open"}) as HTMLButtonElement).disabled).toBe(true);
  expect((within(row(view, "plan")).getByRole("button", {name: "Open"}) as HTMLButtonElement).disabled).toBe(false);
  fireEvent.doubleClick(within(row(view, "budget")).getByText("Budget"));
  row(view, "budget").focus(); fireEvent.keyDown(row(view, "budget"), {key: "Enter"});
  expect(calls.open).toEqual([]);
  fireEvent.doubleClick(within(row(view, "plan")).getByText("Plan"));
  await waitFor(() => expect(calls.open).toEqual(["plan"]));
  const scratch = row(view, "scratch");
  expect(scratch.tabIndex).toBe(0);
  scratch.focus(); fireEvent.keyDown(scratch, {key: "Enter"});
  await waitFor(() => expect(calls.open).toEqual(["plan", "scratch"]));
  fireEvent.click(within(row(view, "plan")).getByRole("button", {name: "Open"}));
  await waitFor(() => expect(calls.open).toEqual(["plan", "scratch", "plan"]));
  // Enter on a control inside the row is the control's, not the row's.
  fireEvent.keyDown(within(row(view, "plan")).getByRole("button", {name: "More actions for Plan"}), {key: "Enter"});
  expect(calls.open).toEqual(["plan", "scratch", "plan"]);
});

const menuItem = async (view: ReturnType<typeof render>, rowName: string, item: string) => {
  fireEvent.click(view.getByRole("button", {name: `More actions for ${rowName}`}));
  const menu = await view.findByRole("menu", {name: `More actions for ${rowName}`});
  // Item names exclude the aria-hidden shortcut hints.
  expect(within(menu).getAllByRole("menuitem").map(element => Array.from(element.childNodes).filter(node => node.nodeName !== "KBD").map(node => node.textContent).join("")))
    .toEqual(["Rename", "Duplicate", "Download", "Delete"]);
  fireEvent.click(within(menu).getByRole("menuitem", {name: item}));
};

it("runs rename, duplicate, download and delete from a row's overflow menu with the inline rename form and delete confirmation", async () => {
  const {controls, calls} = memoryLibrary(sample());
  const {view} = await mount(controls);
  await menuItem(view, "Plan", "Rename");
  const input = within(row(view, "plan")).getByRole("textbox", {name: "Workbook name"}) as HTMLInputElement;
  expect(input.value).toBe("Plan");
  expect(document.activeElement).toBe(input);
  fireEvent.change(input, {target: {value: "Plan B"}});
  fireEvent.submit(input.closest("form")!);
  await waitFor(() => expect(nameOf(row(view, "plan"))).toBe("Plan B"));
  expect(calls.rename).toEqual([["plan", "Plan B"]]);
  await menuItem(view, "Plan B", "Duplicate");
  await waitFor(() => expect(calls.duplicate).toEqual([["plan", "Plan B (copy)"]]));
  await waitFor(() => expect(view.getByRole("button", {name: "More actions for Scratch"}).hasAttribute("disabled")).toBe(false));
  await menuItem(view, "Scratch", "Download");
  await waitFor(() => expect(calls.download).toEqual(["scratch"]));
  await waitFor(() => expect(view.getByRole("button", {name: "More actions for Scratch"}).hasAttribute("disabled")).toBe(false));
  await menuItem(view, "Scratch", "Delete");
  const confirmation = row(view, "scratch");
  expect(confirmation.textContent).toContain("Delete “Scratch” from this browser?");
  expect(calls.remove).toEqual([]);
  fireEvent.click(within(confirmation).getByRole("button", {name: "Cancel"}));
  expect(nameOf(row(view, "scratch"))).toBe("Scratch");
  await menuItem(view, "Scratch", "Delete");
  fireEvent.click(within(row(view, "scratch")).getByRole("button", {name: "Delete"}));
  await waitFor(() => expect(rowIds(view)).toEqual(["budget", "plan"]));
  expect(calls.remove).toEqual(["scratch"]);
});

it("disables row actions while an action runs", async () => {
  let settle!: () => void;
  const {controls} = memoryLibrary(sample(), "budget", {open: () => new Promise<void>(resolve => {settle = resolve;})});
  const {view} = await mount(controls);
  fireEvent.click(within(row(view, "plan")).getByRole("button", {name: "Open"}));
  const disabled = (name: string) => (view.getByRole("button", {name}) as HTMLButtonElement).disabled;
  expect(view.getAllByRole("button", {name: "Open"})).toHaveLength(3);
  expect(view.getAllByRole("button", {name: "Open"}).every(button => (button as HTMLButtonElement).disabled)).toBe(true);
  expect(["More actions for Budget", "More actions for Plan", "More actions for Scratch", "New workbook", "Open…", "Close"].map(disabled))
    .toEqual([true, true, true, true, true, true]);
  fireEvent.keyDown(row(view, "scratch"), {key: "Enter"});
  await act(async () => {settle();});
  await waitFor(() => expect(disabled("More actions for Plan")).toBe(false));
  expect(disabled("Close")).toBe(false);
});

it("reports a refused open as a banner naming the workbook", async () => {
  const {controls} = memoryLibrary(sample(), "budget", {open: async () => {throw new Error("bad bytes");}});
  const {view} = await mount(controls);
  fireEvent.click(within(row(view, "plan")).getByRole("button", {name: "Open"}));
  const banner = await view.findByTestId("workbook-message-text");
  expect(banner.textContent).toMatch(/^Plan could not be opened: /);
});

it("offers the save-failure recovery block with retry, save as new and a confirmed reopen", async () => {
  let retries = 0;
  const {controls, calls} = memoryLibrary(sample(), "budget", {rename: async () => {throw new WorkbookLibrarySaveError();}});
  const {view} = await mount(controls, "en", () => {retries++;});
  await menuItem(view, "Plan", "Rename");
  fireEvent.submit(within(row(view, "plan")).getByRole("textbox").closest("form")!);
  const alert = await view.findByRole("alert");
  expect(alert.querySelector("p")!.textContent).toBe("Could not save this workbook. Retry saving or download a copy before switching.");
  fireEvent.click(within(alert).getByRole("button", {name: "Retry save"}));
  expect(retries).toBe(1);
  expect(within(alert).getByRole("button", {name: "Save as new workbook"})).toBeTruthy();
  fireEvent.click(within(alert).getByRole("button", {name: "Reopen saved version"}));
  expect(alert.textContent).toContain("Discard your unsaved changes");
  expect(calls.reloadSaved).toBe(0);
  fireEvent.click(within(alert).getAllByRole("button", {name: "Reopen saved version"})[1]);
  await waitFor(() => expect(calls.reloadSaved).toBe(1));
});

const nextFrame = () => act(async () => {await new Promise(resolve => requestAnimationFrame(resolve));});
const moreButton = (view: ReturnType<typeof render>, name: string) => view.getByRole("button", {name: `More actions for ${name}`});

it("cancels only the inline rename on Escape, then closes on a further Escape; IME Escape does neither", async () => {
  const {controls, calls} = memoryLibrary(sample());
  const {view, closes} = await mount(controls);
  await menuItem(view, "Plan", "Rename");
  const input = within(row(view, "plan")).getByRole("textbox", {name: "Workbook name"}) as HTMLInputElement;
  fireEvent.change(input, {target: {value: "Draft"}});
  fireEvent.keyDown(input, {key: "Escape", isComposing: true});
  fireEvent.keyDown(input, {key: "Escape", keyCode: 229});
  expect(within(row(view, "plan")).getByRole("textbox", {name: "Workbook name"})).toBe(input);
  expect(closes()).toBe(0);
  fireEvent.keyDown(input, {key: "Escape"});
  expect(within(row(view, "plan")).queryByRole("textbox")).toBeNull();
  expect(nameOf(row(view, "plan"))).toBe("Plan");
  expect(closes()).toBe(0);
  await nextFrame();
  expect(document.activeElement).toBe(moreButton(view, "Plan"));
  // The draft was discarded: renaming again starts from the name.
  await menuItem(view, "Plan", "Rename");
  expect((within(row(view, "plan")).getByRole("textbox") as HTMLInputElement).value).toBe("Plan");
  fireEvent.keyDown(within(row(view, "plan")).getByRole("textbox"), {key: "Escape"});
  await nextFrame();
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(closes()).toBe(1);
  expect(calls.rename).toEqual([]);
});

it("cancels only the inline delete confirmation on Escape and returns focus to the row's overflow button", async () => {
  const {controls, calls} = memoryLibrary(sample());
  const {view, closes} = await mount(controls);
  await menuItem(view, "Scratch", "Delete");
  const cancel = within(row(view, "scratch")).getByRole("button", {name: "Cancel"});
  expect(document.activeElement).toBe(cancel);
  fireEvent.keyDown(cancel, {key: "Escape", isComposing: true});
  expect(row(view, "scratch").textContent).toContain("Delete “Scratch” from this browser?");
  fireEvent.keyDown(cancel, {key: "Escape"});
  expect(nameOf(row(view, "scratch"))).toBe("Scratch");
  expect(closes()).toBe(0);
  await nextFrame();
  expect(document.activeElement).toBe(moreButton(view, "Scratch"));
  fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  expect(closes()).toBe(1);
  expect(calls.remove).toEqual([]);
});

it("returns focus to the row's overflow button after an inline Cancel of rename or delete", async () => {
  const {view} = await mount(memoryLibrary(sample()).controls);
  await menuItem(view, "Plan", "Rename");
  fireEvent.click(within(row(view, "plan")).getByRole("button", {name: "Cancel"}));
  await nextFrame();
  expect(document.activeElement).toBe(moreButton(view, "Plan"));
  await menuItem(view, "Scratch", "Delete");
  fireEvent.click(within(row(view, "scratch")).getByRole("button", {name: "Cancel"}));
  await nextFrame();
  expect(document.activeElement).toBe(moreButton(view, "Scratch"));
});

it("leaves an IME Escape in the search box alone: the query stays and the dialog stays open", async () => {
  const {view, closes} = await mount(memoryLibrary(sample()).controls);
  const search = view.getByRole("searchbox", {name: "Search workbooks"}) as HTMLInputElement;
  fireEvent.change(search, {target: {value: "pla"}});
  fireEvent.keyDown(search, {key: "Escape", isComposing: true});
  fireEvent.keyDown(search, {key: "Escape", keyCode: 229});
  expect(search.value).toBe("pla");
  expect(rowIds(view)).toEqual(["plan"]);
  expect(closes()).toBe(0);
});

it("keeps an unfinished rename without stealing focus when the search filter hides and reveals its row", async () => {
  const {view} = await mount(memoryLibrary(sample()).controls);
  await menuItem(view, "Plan", "Rename");
  fireEvent.change(within(row(view, "plan")).getByRole("textbox"), {target: {value: "Plan draft"}});
  const search = view.getByRole("searchbox", {name: "Search workbooks"}) as HTMLInputElement;
  search.focus();
  fireEvent.change(search, {target: {value: "scr"}});
  expect(rowIds(view)).toEqual(["scratch"]);
  fireEvent.change(search, {target: {value: ""}});
  expect(rowIds(view)).toEqual(["budget", "plan", "scratch"]);
  expect(document.activeElement).toBe(search);
  expect((within(row(view, "plan")).getByRole("textbox") as HTMLInputElement).value).toBe("Plan draft");
});

it("shows — for a last-saved time outside the valid date range and keeps the table usable", async () => {
  const {controls, calls} = memoryLibrary([
    entry("far", {name: "Far future", updatedAt: 8_640_000_000_000_001}),
    entry("plan", {fileName: "Plan.msheet", updatedAt: at(2026, 0, 2, 9, 5)}),
  ], "none");
  const {view} = await mount(controls);
  expect(rows(view).map(item => cells(item)[2])).toEqual(["—", "Jan 2, 2026, 9:05 AM"]);
  fireEvent.click(within(row(view, "far")).getByRole("button", {name: "Open"}));
  await waitFor(() => expect(calls.open).toEqual(["far"]));
});

it("returns focus to the row's overflow button once a download from its menu settles, even a frame later", async () => {
  let settle!: () => void;
  const {controls, calls} = memoryLibrary(sample(), "budget", {download: async id => {
    calls.download.push(id);
    await new Promise<void>(resolve => {settle = resolve;});
    await new Promise(resolve => requestAnimationFrame(resolve));
  }});
  const {view} = await mount(controls);
  await menuItem(view, "Plan", "Download");
  await nextFrame();
  expect(moreButton(view, "Plan").hasAttribute("disabled")).toBe(true);
  await act(async () => {settle();});
  await waitFor(() => expect(document.activeElement).toBe(moreButton(view, "Plan")));
  expect(calls.download).toEqual(["plan"]);
});

it("starts rename with F2 and the delete confirmation with Delete on a focused row, shown as menu shortcuts", async () => {
  const {view} = await mount(memoryLibrary(sample()).controls);
  fireEvent.click(moreButton(view, "Plan"));
  const menu = await view.findByRole("menu", {name: "More actions for Plan"});
  expect(Array.from(menu.querySelectorAll("kbd")).map(key => key.textContent)).toEqual(["F2", "Del"]);
  fireEvent.keyDown(menu, {key: "Escape"});
  const plan = row(view, "plan");
  plan.focus(); fireEvent.keyDown(plan, {key: "F2"});
  expect((within(row(view, "plan")).getByRole("textbox", {name: "Workbook name"}) as HTMLInputElement).value).toBe("Plan");
  fireEvent.click(within(row(view, "plan")).getByRole("button", {name: "Cancel"}));
  // Delete is allowed on the current workbook's row, as its menu allows it.
  const budget = row(view, "budget");
  budget.focus(); fireEvent.keyDown(budget, {key: "Delete"});
  expect(row(view, "budget").textContent).toContain("Delete “Budget” from this browser?");
  // Keys on a control inside the row are the control's.
  fireEvent.keyDown(moreButton(view, "Scratch"), {key: "F2"});
  fireEvent.keyDown(moreButton(view, "Scratch"), {key: "Delete"});
  expect(nameOf(row(view, "scratch"))).toBe("Scratch");
});

it("ignores F2 and Delete on a row while an action runs", async () => {
  let settle!: () => void;
  const {controls} = memoryLibrary(sample(), "budget", {open: () => new Promise<void>(resolve => {settle = resolve;})});
  const {view} = await mount(controls);
  fireEvent.click(within(row(view, "plan")).getByRole("button", {name: "Open"}));
  fireEvent.keyDown(row(view, "scratch"), {key: "F2"});
  fireEvent.keyDown(row(view, "plan"), {key: "Delete"});
  expect(view.queryAllByRole("textbox")).toHaveLength(0);
  expect(rows(view).map(nameOf)).toEqual(["Budget", "Plan", "Scratch"]);
  await act(async () => {settle();});
});

it("opens nothing on a double click on the overflow button or on an inactive row's delete prompt", async () => {
  const {controls, calls} = memoryLibrary(sample());
  const {view} = await mount(controls);
  fireEvent.doubleClick(moreButton(view, "Plan"));
  await menuItem(view, "Scratch", "Delete");
  fireEvent.doubleClick(within(row(view, "scratch")).getByText("Delete “Scratch” from this browser?"));
  fireEvent.doubleClick(row(view, "scratch"));
  await act(async () => {});
  expect(calls.open).toEqual([]);
});

it("shows the original file name under the name when it differs from the name and its extension, truncated with a title", async () => {
  const {view} = await mount(memoryLibrary([
    entry("a", {name: "Budget", fileName: "Budget.xlsx", source: {name: "Budget 2025.xlsx", size: 1, lastModified: 1}, updatedAt: 3}),
    entry("b", {name: "Budget", fileName: "Budget.xlsx", source: {name: "Budget.xlsx", size: 1, lastModified: 1}, updatedAt: 2}),
    entry("c", {fileName: "Plan.msheet", updatedAt: 1}),
  ], "none").controls);
  const files = rows(view).map(item => item.querySelector<HTMLElement>('[data-testid="library-entry-file"]'));
  expect(files.map(file => file?.textContent ?? null)).toEqual(["Budget 2025.xlsx", null, null]);
  expect(files[0]!.title).toBe("Budget 2025.xlsx");
  expect(files[0]!.className).toContain("truncate");
});

it("refreshes on window focus and after a completed download, updating sizes and order", async () => {
  let listing = sample();
  const {controls} = memoryLibrary([], "budget", {list: async () => listing, download: async () => {
    listing = listing.map(item => item.id === "scratch" ? {...item, size: 2_000, updatedAt: at(2026, 5, 1, 8, 0)} : item);
  }});
  const {view} = await mount(controls);
  expect(rowIds(view)).toEqual(["budget", "plan", "scratch"]);
  listing = [{...listing[1], size: 45_600, updatedAt: at(2026, 4, 1, 8, 0)}, listing[0], listing[2]];
  await act(async () => {window.dispatchEvent(new Event("focus"));});
  await waitFor(() => expect(rowIds(view)).toEqual(["plan", "budget", "scratch"]));
  expect(cells(row(view, "plan"))[3]).toBe("45.6 kB");
  await menuItem(view, "Scratch", "Download");
  await waitFor(() => expect(rowIds(view)).toEqual(["scratch", "plan", "budget"]));
  expect(cells(row(view, "scratch"))[3]).toBe("2.0 kB");
});

it("keeps equal last-saved times in listed order in both directions", async () => {
  const {view} = await mount(memoryLibrary([
    entry("x", {name: "X", updatedAt: 5}), entry("y", {name: "Y", updatedAt: 5}), entry("old", {name: "Old", updatedAt: 1}), entry("z", {name: "Z", updatedAt: 5}),
  ], "none").controls);
  expect(rowIds(view)).toEqual(["x", "y", "z", "old"]);
  fireEvent.click(within(header(view, "Last saved")).getByRole("button"));
  expect(rowIds(view)).toEqual(["old", "x", "y", "z"]);
});
