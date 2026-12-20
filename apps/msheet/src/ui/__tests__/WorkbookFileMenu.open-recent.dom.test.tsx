// @vitest-environment jsdom
// File > Open recent with an in-memory library standing in for the browser library (the mounted host:
// WorkbookWorkspace.files.dom.test.tsx). The clock is frozen in 2026, so times in 2026 show without the year.
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, beforeEach, expect, it, vi} from "vitest";
import type {ComponentProps} from "react";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {synchronousPivotComputationExecutor, type PivotComputationExecutor} from "@msheet/pivot";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {WorkbookLibraryConflict, type WorkbookLibraryEntry} from "../../browser-persistence/workbook-library";
import {WorkbookLibrarySaveError} from "../../browser-persistence/workbook-library-host";
import type {WorkbookLibraryControls} from "../WorkbookLibraryDialog";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("File menu tests must not load the legacy store.");});

beforeEach(() => {vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date(2026, 5, 1, 12, 0));});
afterEach(() => {cleanup(); vi.useRealTimers(); vi.restoreAllMocks(); localStorage.clear();});

const at = (...parts: [number, number, number, number, number, number?]) => new Date(...parts).getTime();
const entry = (id: string, overrides: Partial<WorkbookLibraryEntry>): WorkbookLibraryEntry =>
  ({id, name: null, fileName: null, source: null, size: null, createdAt: 0, updatedAt: 0, version: 1, ...overrides});
/** A library listing `entries()` on each read (counted), recording opens; `overrides` replace its calls. */
function library(entries: () => WorkbookLibraryEntry[], activeId: string, overrides: Partial<WorkbookLibraryControls> = {}) {
  const opened: string[] = [], reads = {count: 0};
  const controls: WorkbookLibraryControls = {activeId, list: async () => {reads.count++; return entries();}, open: async id => {opened.push(id);},
    rename: async () => {}, duplicate: async () => {}, remove: async () => {}, download: async () => {}, reloadSaved: async () => {}, saveAsNew: async () => {}, ...overrides};
  return {controls, opened, reads};
}
type Props = Partial<ComponentProps<typeof WorkbookWorkspace>>;
async function mount(props: Props = {}, executor?: PivotComputationExecutor) {
  mockGridLayout();
  const session = createWorkbookSession({rows: 20, cols: 12, ...executor ? {pivotComputationExecutor: executor} : {}}, () => {});
  const controller = new WorkbookInteractionController(session, () => {});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}} onNewWorkbook={() => {}} onOpenFile={async () => {}}
    library={library(() => [], "d").controls} workbookId="d" viewport={{width: 1200, height: 600, scrollLeft: 0, scrollTop: 0}} {...props} />);
  return {view, session, controller, dispose: () => act(async () => {view.unmount(); controller.dispose(); session.dispose();})};
}
const fileTrigger = (container: HTMLElement) => container.querySelector<HTMLElement>('[aria-controls="app-menu-file"]')!;
const openFile = (container: HTMLElement) => {if (fileTrigger(container).getAttribute("aria-expanded") !== "true") fireEvent.click(fileTrigger(container));};
/** Opens File > Open recent with the pointer and returns its menu. */
const openRecent = (container: HTMLElement) => {
  openFile(container);
  fireEvent.click(within(container).getByTestId("app-menu-submenu-file-open-recent"), {detail: 1});
  return within(document.body).getByTestId("app-menu-submenu-file-open-recent-menu");
};
/** The submenu's rows: the label, " · " and the secondary line, and "(disabled)". */
const rows = (menu: HTMLElement) => Array.from(menu.querySelectorAll<HTMLElement>(":scope > [role=separator], :scope > [role^=menuitem]")).map(row => {
  if (row.getAttribute("role") === "separator") return "—";
  const lines = Array.from(row.querySelectorAll<HTMLElement>(":scope > span.flex-col > span")).map(line => line.textContent);
  const text = lines.length ? lines.join(" · ") : row.querySelector(":scope > span.flex-1")!.textContent;
  return (row as HTMLButtonElement).disabled ? `${text} (disabled)` : text;
});
const loadedRows = async (menu: HTMLElement) => {
  await waitFor(() => expect(menu.querySelector("[data-menu-status=loading]")).toBeNull());
  return rows(menu);
};
/** Ten workbooks saved on different days, listed out of order; "d" is the current one. */
const ten = () => [
  entry("a", {name: "Budget", updatedAt: at(2026, 2, 5, 14, 30)}),
  entry("b", {fileName: "Quarterly report.xlsx", updatedAt: at(2026, 2, 9, 8, 0)}),
  entry("c", {updatedAt: at(2026, 1, 20, 17, 45)}),
  entry("d", {name: "Current", updatedAt: at(2026, 2, 12, 10, 0)}),
  entry("e", {name: "Plan", fileName: "Plan.msheet", updatedAt: at(2026, 0, 2, 9, 5)}),
  entry("f", {name: "Old notes", updatedAt: at(2025, 5, 1, 12, 0)}),
  entry("g", {name: "Invoices", updatedAt: at(2026, 2, 11, 16, 15)}),
  entry("h", {name: "Scratch", updatedAt: at(2025, 11, 31, 23, 59)}),
  entry("i", {name: "Oldest", updatedAt: at(2025, 0, 15, 7, 0)}),
  entry("j", {name: "Travel", updatedAt: at(2026, 1, 1, 13, 20)}),
];
const deferred = <T,>() => {
  let resolve!: (value: T) => void, reject!: (error: unknown) => void;
  const promise = new Promise<T>((done, fail) => {resolve = done; reject = fail;});
  return {promise, resolve, reject};
};

it("lists the 8 most recently saved other workbooks, newest first, with their last saved time (the year only when not this year)", async () => {
  const host = await mount({library: library(ten, "d").controls});
  try {
    const menu = openRecent(host.view.container);
    expect(await loadedRows(menu)).toEqual([
      "Invoices · Mar 11, 4:15 PM", "Quarterly report · Mar 9, 8:00 AM", "Budget · Mar 5, 2:30 PM", "Untitled spreadsheet · Feb 20, 5:45 PM",
      "Travel · Feb 1, 1:20 PM", "Plan · Jan 2, 9:05 AM", "Scratch · Dec 31, 2025, 11:59 PM", "Old notes · Jun 1, 2025, 12:00 PM"]);
    // Every row shows the workbook icon; none leaves an empty icon column.
    expect(Array.from(menu.querySelectorAll("[data-menu-icon-slot]")).map(slot => slot.getAttribute("data-menu-icon-kind"))).toEqual(Array(8).fill("icon"));
  } finally {await host.dispose();}
});

it("lists them in French under “Classeurs récents”", async () => {
  const entries = () => [entry("a", {name: "Budget", updatedAt: at(2026, 2, 5, 14, 30)}), entry("b", {name: "Plan", updatedAt: at(2025, 0, 2, 9, 5)}),
    entry("c", {name: "Courant", updatedAt: at(2026, 2, 6, 9, 0)})];
  const host = await mount({displayLanguage: "fr", library: library(entries, "c").controls});
  try {
    openFile(host.view.container);
    expect(within(host.view.container).getByTestId("app-menu-submenu-file-open-recent").textContent).toBe("Classeurs récents");
    expect(await loadedRows(openRecent(host.view.container))).toEqual(["Budget · 5 mars, 14:30", "Plan · 2 janv. 2025, 09:05"]);
  } finally {await host.dispose();}
});

it("tells apart workbooks of the same name saved in the same minute by seconds, then by file name, and opens each one's own workbook", async () => {
  const entries = () => [
    entry("early", {name: "Budget", updatedAt: at(2026, 0, 2, 9, 5, 1)}), entry("late", {name: "Budget", updatedAt: at(2026, 0, 2, 9, 5, 52)}),
    entry("other", {name: "Budget", updatedAt: at(2026, 0, 2, 10, 0)}),
    entry("x", {name: "Plan", fileName: "Plan.xlsx", updatedAt: at(2026, 0, 1, 8, 0, 30)}), entry("m", {name: "Plan", fileName: "Plan (old).msheet", updatedAt: at(2026, 0, 1, 8, 0, 30)}),
  ];
  const {controls, opened} = library(entries, "d"), host = await mount({library: controls});
  try {
    const menu = openRecent(host.view.container);
    expect(await loadedRows(menu)).toEqual(["Budget · Jan 2, 10:00 AM", "Budget · Jan 2, 9:05:52 AM", "Budget · Jan 2, 9:05:01 AM",
      "Plan · Jan 1, 8:00:30 AM · Plan.xlsx", "Plan · Jan 1, 8:00:30 AM · Plan (old).msheet"]);
    for (const name of ["Budget Jan 2, 9:05:01 AM", "Budget Jan 2, 9:05:52 AM", "Plan Jan 1, 8:00:30 AM · Plan (old).msheet"]) {
      const again = openRecent(host.view.container);
      await loadedRows(again);
      const item = within(again).getByRole("menuitem", {name}) as HTMLButtonElement;
      await waitFor(() => expect(item.disabled).toBe(false));
      fireEvent.click(item);
    }
    expect(opened).toEqual(["early", "late", "m"]);
  } finally {await host.dispose();}
});

it("keeps a long name to the submenu's width with the full name as its tooltip", async () => {
  const name = "Consolidated quarterly budget forecast for the northern region";
  expect(name).toHaveLength(62);
  const host = await mount({library: library(() => [entry("a", {name, updatedAt: at(2026, 2, 5, 14, 30)})], "d").controls});
  try {
    const menu = openRecent(host.view.container);
    await loadedRows(menu);
    const item = within(menu).getByRole("menuitem", {name: `${name} Mar 5, 2:30 PM`});
    expect(item.title).toBe(name);
    expect(item.querySelector(":scope > span.flex-col > span")!.className).toContain("truncate");
    expect(menu.style.width).toBe("252px");
  } finally {await host.dispose();}
});

it.each([
  ["en", "No other workbooks (disabled)", "Loading… (disabled)", "Workbooks unavailable (disabled)"],
  ["fr", "Aucun autre classeur (disabled)", "Chargement… (disabled)", "Classeurs indisponibles (disabled)"],
] as const)("shows one disabled row in %s while loading, when empty and when the list cannot be read", async (language, empty, loading, failed) => {
  const reads: ReturnType<typeof deferred<WorkbookLibraryEntry[]>>[] = [], errors: unknown[] = [];
  const list = () => {const read = deferred<WorkbookLibraryEntry[]>(); reads.push(read); return read.promise;};
  const host = await mount({displayLanguage: language, onError: error => {errors.push(error);}, library: library(() => [], "d", {list}).controls});
  try {
    let menu = openRecent(host.view.container);
    await act(async () => {});
    expect(rows(menu)).toEqual([loading]);
    await act(async () => {reads[0]!.resolve([entry("d", {name: "Current"})]);});
    expect(rows(menu)).toEqual([empty]);
    fireEvent.click(fileTrigger(host.view.container));
    menu = openRecent(host.view.container);
    await act(async () => {});
    const failure = new Error("storage blocked");
    await act(async () => {reads[1]!.reject(failure);});
    expect(rows(menu)).toEqual([failed]);
    expect(errors).toEqual([failure]);
  } finally {await host.dispose();}
});

it("does not report a failed read that a later read superseded", async () => {
  const reads: ReturnType<typeof deferred<WorkbookLibraryEntry[]>>[] = [], errors: unknown[] = [];
  const list = () => {const read = deferred<WorkbookLibraryEntry[]>(); reads.push(read); return read.promise;};
  const host = await mount({onError: error => {errors.push(error);}, library: library(() => [], "d", {list}).controls});
  try {
    openRecent(host.view.container);
    // Leaving the submenu (focus on another File item) and entering it again reads again.
    act(() => (host.view.container.querySelector('[data-command-id="file-new-workbook"]') as HTMLElement).focus());
    const menu = openRecent(host.view.container);
    await act(async () => {});
    expect(reads).toHaveLength(2);
    await act(async () => {reads[1]!.resolve([entry("a", {name: "Budget", updatedAt: at(2026, 2, 5, 14, 30)})]);});
    await act(async () => {reads[0]!.reject(new Error("stale"));});
    expect(rows(menu)).toEqual(["Budget · Mar 5, 2:30 PM"]);
    expect(errors).toEqual([]);
    expect(host.view.queryByTestId("workbook-operation-error")).toBeNull();
  } finally {await host.dispose();}
});

it("starts reading the library when the File menu opens, and shows the read of the latest File open", async () => {
  let entries = [entry("a", {name: "Budget", updatedAt: at(2026, 2, 5, 14, 30)})];
  const {controls, reads} = library(() => entries, "d"), host = await mount({library: controls});
  try {
    openFile(host.view.container);
    await act(async () => {});
    expect(reads.count).toBe(1);
    fireEvent.click(fileTrigger(host.view.container));
    entries = [...entries, entry("b", {name: "Saved in another tab", updatedAt: at(2026, 2, 7, 11, 0)})];
    expect(await loadedRows(openRecent(host.view.container))).toEqual(["Saved in another tab · Mar 7, 11:00 AM", "Budget · Mar 5, 2:30 PM"]);
    expect(reads.count).toBe(2);
  } finally {await host.dispose();}
});

it("opens the chosen workbook through the library, closes the menu and returns focus to the grid", async () => {
  const {controls, opened} = library(ten, "d"), host = await mount({library: controls});
  try {
    const menu = openRecent(host.view.container);
    await loadedRows(menu);
    fireEvent.click(within(menu).getByRole("menuitem", {name: "Budget Mar 5, 2:30 PM"}));
    expect(opened).toEqual(["a"]);
    expect(host.view.container.querySelector("#app-menu-file")).toBeNull();
    await waitFor(() => expect(document.activeElement).toBe(host.view.getByTestId("workbook-grid")));
  } finally {await host.dispose();}
});

it("reports a conflict or a failed save as an error row and a refused open as the refusal banner", async () => {
  const failures: unknown[] = [new WorkbookLibraryConflict(), new WorkbookLibrarySaveError(), new Error("bad bytes")];
  const host = await mount({library: library(ten, "d", {open: async () => {throw failures.shift();}}).controls});
  try {
    const choose = async (name: string) => {const menu = openRecent(host.view.container); await loadedRows(menu); fireEvent.click(within(menu).getByRole("menuitem", {name}));};
    await choose("Budget Mar 5, 2:30 PM");
    expect((await host.view.findByTestId("workbook-open-recent-error")).textContent)
      .toContain("This workbook changed or was deleted in another tab. Download your copy before reopening it.");
    await choose("Plan Jan 2, 9:05 AM");
    await waitFor(() => expect(host.view.getByTestId("workbook-open-recent-error").textContent)
      .toContain("Could not save this workbook. Retry saving or download a copy before switching."));
    await choose("Travel Feb 1, 1:20 PM");
    expect((await host.view.findByTestId("workbook-open-recent-refusal")).textContent).toBe("Travel could not be opened: the file could not be read.");
    expect(host.view.queryByTestId("workbook-open-recent-error")).toBeNull();
  } finally {await host.dispose();}
});

/** Every listed row is disabled, and choosing one opens nothing. */
async function expectAllDisabled(container: HTMLElement, opened: readonly string[]) {
  const menu = openRecent(container), listed = await loadedRows(menu), before = [...opened];
  expect(listed).toHaveLength(8);
  expect(listed.filter(row => !row.endsWith("(disabled)"))).toEqual([]);
  fireEvent.click(within(menu).getByRole("menuitem", {name: "Budget Mar 5, 2:30 PM"}));
  expect(opened).toEqual(before);
}

it("disables the workbooks while a cell is being edited", async () => {
  const {controls, opened} = library(ten, "d"), host = await mount({library: controls});
  try {
    act(() => {host.session.beginEdit("draft");});
    await expectAllDisabled(host.view.container, opened);
  } finally {await host.dispose();}
});

/** Mounts with a pivot whose refresh waits for `release`: a command stays pending (pendingCommandCount 1) until then. */
async function mountWithPendingRefresh(props: Props) {
  const releases: (() => void)[] = [];
  let hold = false;
  const executor: PivotComputationExecutor = {execute(input, options) {
    const execution = synchronousPivotComputationExecutor.execute(input, options);
    const gate = hold ? new Promise<void>(resolve => releases.push(resolve)) : Promise.resolve();
    return {result: Promise.all([execution.result, gate]).then(([output]) => output), get allocatedCells() {return execution.allocatedCells;}, cancel() {execution.cancel();}};
  }};
  const host = await mount(props, executor), {session} = host;
  await act(async () => {
    await session.execute({kind: "sheet.create", name: "Report"});
    await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
    await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}});
  });
  hold = true;
  let refresh: Promise<unknown> | undefined;
  act(() => {refresh = session.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});});
  await waitFor(() => expect(releases).toHaveLength(1));
  expect(session.snapshot().pendingCommandCount).toBe(1);
  return {...host, release: async () => {releases[0]!(); await act(async () => {await refresh;});}};
}

it("disables the workbooks while a calculation is running, until it settles", async () => {
  const {controls, opened} = library(ten, "d"), host = await mountWithPendingRefresh({library: controls});
  try {
    await expectAllDisabled(host.view.container, opened);
    fireEvent.click(fileTrigger(host.view.container));
    await host.release();
    const menu = openRecent(host.view.container);
    await loadedRows(menu);
    fireEvent.click(within(menu).getByRole("menuitem", {name: "Budget Mar 5, 2:30 PM"}));
    expect(opened).toEqual(["a"]);
  } finally {await host.dispose();}
});

it("disables Make a copy, like New workbook, while a calculation is running, until it settles", async () => {
  const onMakeCopy = vi.fn(async () => {}), host = await mountWithPendingRefresh({onMakeCopy});
  try {
    const item = (id: string) => host.view.container.querySelector<HTMLButtonElement>(`[data-command-id="${id}"]`)!;
    openFile(host.view.container);
    expect([item("file-new-workbook").disabled, item("file-make-copy").disabled]).toEqual([true, true]);
    fireEvent.click(item("file-make-copy"));
    expect(onMakeCopy).not.toHaveBeenCalled();
    fireEvent.click(fileTrigger(host.view.container));
    await host.release();
    openFile(host.view.container);
    expect([item("file-new-workbook").disabled, item("file-make-copy").disabled]).toEqual([false, false]);
    fireEvent.click(item("file-make-copy"));
    expect(onMakeCopy).toHaveBeenCalledOnce();
  } finally {await host.dispose();}
});

it("disables the workbooks while an open is in flight", async () => {
  const open = deferred<void>(), opened: string[] = [];
  const host = await mount({library: library(ten, "d", {open: id => {opened.push(id); return open.promise;}}).controls});
  try {
    const menu = openRecent(host.view.container);
    await loadedRows(menu);
    fireEvent.click(within(menu).getByRole("menuitem", {name: "Invoices Mar 11, 4:15 PM"}));
    expect(opened).toEqual(["g"]);
    await expectAllDisabled(host.view.container, opened);
    fireEvent.click(fileTrigger(host.view.container));
    await act(async () => {open.resolve();});
    const again = openRecent(host.view.container);
    expect((await loadedRows(again)).filter(row => row.endsWith("(disabled)"))).toEqual([]);
  } finally {await host.dispose();}
});

it("is reached with the keyboard: ArrowRight opens it on its first workbook, Enter opens the focused one", async () => {
  const {controls, opened} = library(ten, "d"), host = await mount({library: controls});
  try {
    const trigger = fileTrigger(host.view.container);
    act(() => trigger.focus());
    fireEvent.keyDown(trigger, {key: "ArrowDown"});
    const press = (key: string) => fireEvent.keyDown(document.activeElement!, {key});
    expect(document.activeElement?.getAttribute("data-command-id")).toBe("file-new-workbook");
    press("ArrowDown"); press("ArrowDown");
    expect(document.activeElement).toBe(host.view.getByTestId("app-menu-submenu-file-open-recent"));
    press("ArrowRight");
    const menu = within(document.body).getByTestId("app-menu-submenu-file-open-recent-menu");
    await waitFor(() => expect(document.activeElement).toBe(within(menu).getByRole("menuitem", {name: "Invoices Mar 11, 4:15 PM"})));
    press("ArrowDown");
    expect(document.activeElement).toBe(within(menu).getByRole("menuitem", {name: "Quarterly report Mar 9, 8:00 AM"}));
    press("Enter");
    expect(opened).toEqual(["b"]);
  } finally {await host.dispose();}
});

it("while loading, ArrowRight takes focus into the submenu, Escape closes only the submenu, and the first workbook gets focus once loaded", async () => {
  const reads: ReturnType<typeof deferred<WorkbookLibraryEntry[]>>[] = [];
  const list = () => {const read = deferred<WorkbookLibraryEntry[]>(); reads.push(read); return read.promise;};
  const host = await mount({library: library(() => [], "d", {list}).controls});
  try {
    const press = (key: string) => fireEvent.keyDown(document.activeElement!, {key});
    act(() => fileTrigger(host.view.container).focus());
    fireEvent.keyDown(fileTrigger(host.view.container), {key: "ArrowDown"});
    press("ArrowDown"); press("ArrowDown");
    const trigger = host.view.getByTestId("app-menu-submenu-file-open-recent");
    press("ArrowRight");
    expect(document.activeElement).toBe(within(document.body).getByTestId("app-menu-submenu-file-open-recent-menu"));
    press("Escape");
    expect(within(document.body).queryByTestId("app-menu-submenu-file-open-recent-menu")).toBeNull();
    expect(host.view.container.querySelector("#app-menu-file")).not.toBeNull();
    expect(document.activeElement).toBe(trigger);
    press("ArrowRight");
    await act(async () => {reads[1]!.resolve(ten());});
    expect(document.activeElement?.textContent).toBe("Invoices Mar 11, 4:15 PM");
  } finally {await host.dispose();}
});

it("offers no command finder entry for recent workbooks", async () => {
  const host = await mount({library: library(ten, "d").controls});
  try {
    fireEvent.click(within(host.view.container).getByTestId("workbook-command-finder-open"));
    const finder = await waitFor(() => within(document.body).getByTestId("command-finder-layer"));
    fireEvent.change(within(finder).getByTestId("command-finder-input"), {target: {value: "recent"}});
    expect(finder.querySelectorAll('[role="option"]')).toHaveLength(0);
  } finally {await host.dispose();}
});

it("after a switch that replaces the workspace, focuses the opened workbook's grid once it mounts, not another workbook's, and not over the user's focus", async () => {
  mockGridLayout();
  const frames: FrameRequestCallback[] = [];
  vi.spyOn(window, "requestAnimationFrame").mockImplementation(callback => {frames.push(callback); return frames.length;});
  const flushFrames = (count: number) => act(() => {for (let index = 0; index < count; index++) frames.splice(0).forEach(frame => frame(0));});
  const sessions = ["d", "g", "a", "b"].map(() => createWorkbookSession({rows: 20, cols: 10}, () => {}));
  const opens: ReturnType<typeof deferred<void>>[] = [];
  const controls = library(ten, "d", {open: () => {const open = deferred<void>(); opens.push(open); return open.promise;}}).controls;
  const workspace = (index: number, workbookId: string) => {
    const session = sessions[index]!, controller = new WorkbookInteractionController(session, () => {});
    return <WorkbookWorkspace key={workbookId} session={session} controller={controller} displayLanguage="en" onError={() => {}} onNewWorkbook={() => {}}
      library={{...controls, activeId: workbookId}} workbookId={workbookId} viewport={{width: 1200, height: 600, scrollLeft: 0, scrollTop: 0}} />;
  };
  const view = render(<><input aria-label="Elsewhere" />{workspace(0, "d")}</>);
  const grid = (id: string) => view.container.querySelector<HTMLElement>(`[data-workbook-id="${id}"] [data-testid="workbook-grid"]`);
  try {
    const choose = async (name: string) => {
      const menu = openRecent(view.container);
      await flushFrames(1);
      await loadedRows(menu);
      fireEvent.click(within(menu).getByRole("menuitem", {name}));
    };
    await choose("Budget Mar 5, 2:30 PM");
    // Another workbook's workspace replaces this one first (as after a switch in another flow): its grid is not focused.
    view.rerender(<><input aria-label="Elsewhere" />{workspace(1, "g")}</>);
    await act(async () => {opens[0]!.resolve();});
    act(() => (document.activeElement as HTMLElement | null)?.blur());
    await flushFrames(5);
    expect(document.activeElement).toBe(document.body);
    // The opened workbook's workspace mounts several frames later and takes focus.
    view.rerender(<><input aria-label="Elsewhere" />{workspace(2, "a")}</>);
    await flushFrames(1);
    expect(document.activeElement).toBe(grid("a"));
    // The next switch: the user focuses another control before the grid mounts, and keeps it.
    await choose("Quarterly report Mar 9, 8:00 AM");
    view.rerender(<><input aria-label="Elsewhere" /></>);
    await act(async () => {opens[1]!.resolve();});
    act(() => view.getByRole("textbox", {name: "Elsewhere"}).focus());
    view.rerender(<><input aria-label="Elsewhere" />{workspace(3, "b")}</>);
    await flushFrames(3);
    expect(document.activeElement).toBe(view.getByRole("textbox", {name: "Elsewhere"}));
    expect(grid("b")).not.toBeNull();
  } finally {view.unmount(); for (const session of sessions) session.dispose();}
});
