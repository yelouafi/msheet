// @vitest-environment jsdom
// Where focus goes when a workspace dialog closes: every one of these returns it to the grid, whichever control opened
// it and whether it closed by Cancel or Escape.
import {runAppMenuCommand, toolbarTools} from "./workbook-toolbar-test-helpers";
import {act, cleanup, fireEvent, render, waitFor, within, type RenderResult} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Replacement workspace must not load the legacy store.");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
afterEach(() => {cleanup(); vi.restoreAllMocks();});

const viewport = {width: 800, height: 500, scrollLeft: 0, scrollTop: 0};
function mockCanvas() {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get: (target, key) => Reflect.get(target, key) ?? (() => {})});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
}

const clickOpener = (opener: HTMLElement) => {opener.focus(); fireEvent.click(opener);};
const openFromFinder = (query: string, option: string) => {
  fireEvent.keyDown(document, {key: "/", altKey: true});
  const finder = within(document.body).getByRole("dialog", {name: "Command finder"});
  fireEvent.change(within(finder).getByTestId("command-finder-input"), {target: {value: query}});
  fireEvent.click(within(finder).getByRole("option", {name: new RegExp(option)}));
};

type Case = [name: string, dialogName: string, open: (view: RenderResult) => void];
const cases: Case[] = [
  ["note", "Add note · A1", () => openFromFinder("add note", "Add note")],
  ["hyperlink", "Insert link", view => {runAppMenuCommand(view.container, "insert-hyperlink");}],
  ["remove duplicates", "Remove Duplicates", view => clickOpener(toolbarTools(view.container).getByTestId("workbook-remove-duplicates"))],
  ["fill series", "Fill series", view => {runAppMenuCommand(view.container, "fill-series");}],
  ["create pivot", "Create PivotTable", view => clickOpener(toolbarTools(view.container).getByRole("button", {name: "Create PivotTable"}))],
  ["protection", "Protect Sheet · Sheet1", view => {runAppMenuCommand(view.container, "protect-sheet");}],
];

it.each(cases.filter(([name]) => name !== "note"))("closes only the %s dialog on Escape, keeping the Find card and its query", async (_name, dialogName, open) => {
  mockCanvas();
  const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("Month\tSales\nJan\t10\nJan\t10");
  act(() => {session.goTo("A1:B3");});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
  try {
    fireEvent.keyDown(view.getByTestId("workbook-grid"), {key: "f", ctrlKey: true});
    fireEvent.change(view.getByTestId("find-query-input"), {target: {value: "Jan"}});
    open(view);
    const dialog = await within(document.body).findByRole("dialog", {name: dialogName});
    await waitFor(() => expect(dialog.contains(document.activeElement)).toBe(true));
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    expect(within(document.body).queryByRole("dialog", {name: dialogName})).toBeNull();
    expect(within(document.body).getAllByRole("dialog").map(shown => shown.getAttribute("aria-label"))).toEqual(["Find"]);
    expect((view.getByTestId("find-query-input") as HTMLInputElement).value).toBe("Jan");
  } finally {await act(async () => {view.unmount(); controller.dispose(); session.dispose();});}
});

it.each(cases.flatMap(([name, ...rest]) => (["cancel", "escape"] as const).map(how => [name, how, ...rest] as const)))(
  "returns focus to the grid when the %s dialog closes by %s", async (_name, how, dialogName, open) => {
    mockCanvas();
    const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
    await session.pasteText("Month\tSales\nJan\t10\nJan\t10");
    act(() => {session.goTo("A1:B3");});
    const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}} />);
    try {
      open(view);
      const dialog = await within(document.body).findByRole("dialog", {name: dialogName});
      await waitFor(() => expect(dialog.contains(document.activeElement)).toBe(true));
      if (how === "cancel") fireEvent.click(within(dialog).getByRole("button", {name: "Cancel"}));
      else fireEvent.keyDown(document.activeElement!, {key: "Escape"});
      await waitFor(() => expect(within(document.body).queryAllByRole("dialog")).toHaveLength(0));
      await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("workbook-grid")));
      expect(session.snapshot().history.undoDepth).toBe(1);
    } finally {await act(async () => {view.unmount(); controller.dispose(); session.dispose();});}
  });

// Settings, text to columns, color themes, CSV import, the workbook library, data validation, the named range manager
// and Go To return focus to the grid. Menu commands return focus to the sheet before they open a dialog, so a dialog
// opened from the menu bar (the library from File > Workbooks) also returns it there.
const emptyLibrary = {activeId: "active", list: async () => [], open: async () => {}, rename: async () => {}, duplicate: async () => {},
  remove: async () => {}, download: async () => {}, reloadSaved: async () => {}, saveAsNew: async () => {}};
const csvFile = {name: "people.csv", size: 9, type: "", text: async () => "Ada,Linus"} as File;
type ReturnCase = [name: string, dialogName: string, closeButton: "Cancel" | "Close", returnsTo: "grid" | "opener",
  open: (view: RenderResult) => HTMLElement | undefined];
const opened = (opener: HTMLElement) => {clickOpener(opener); return opener;};
const returnCases: ReturnCase[] = [
  ["settings", "Global settings", "Cancel", "grid", view => opened(toolbarTools(view.container).getByRole("button", {name: "Settings"}))],
  ["text to columns", "Text to Columns", "Cancel", "grid", view => opened(toolbarTools(view.container).getByTestId("workbook-text-to-columns"))],
  ["color themes", "Workbook color themes", "Cancel", "grid", () => {openFromFinder("color themes", "Workbook color themes"); return undefined;}],
  ["CSV import", "Import CSV/TSV", "Cancel", "grid", view => {fireEvent.change(view.getByTestId("delimited-text-file-input"), {target: {files: [csvFile]}}); return undefined;}],
  ["library", "Workbooks", "Close", "grid", view => {runAppMenuCommand(view.container, "file-workbooks"); return undefined;}],
  ["data validation", "Data validation", "Cancel", "grid", view => {runAppMenuCommand(view.container, "data-validation"); return undefined;}],
  ["named range manager", "Named Range Manager", "Close", "grid", view => {runAppMenuCommand(view.container, "named-range-manager"); return undefined;}],
  ["go to", "Go To", "Cancel", "grid", view => {runAppMenuCommand(view.container, "go-to"); return undefined;}],
];

it.each(returnCases.flatMap(([name, ...rest]) => (["button", "escape"] as const).map(how => [name, how, ...rest] as const)))(
  "returns focus when the %s dialog closes by %s", async (_name, how, dialogName, closeButton, returnsTo, open) => {
    mockCanvas();
    const session = createWorkbookSession({}, () => {}), controller = new WorkbookInteractionController(session, () => {});
    await session.pasteText("a,b\nc,d");
    act(() => {session.goTo("A1:A2");});
    const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" viewport={viewport} onError={() => {}}
      onDisplayLanguageChange={() => {}} library={emptyLibrary} onNewWorkbook={() => {}} />);
    try {
      const opener = open(view);
      const dialog = await within(document.body).findByRole("dialog", {name: dialogName});
      await waitFor(() => expect(dialog.contains(document.activeElement)).toBe(true));
      if (how === "button") fireEvent.click(within(dialog).getByRole("button", {name: closeButton}));
      else fireEvent.keyDown(document.activeElement!, {key: "Escape"});
      await waitFor(() => expect(within(document.body).queryAllByRole("dialog")).toHaveLength(0));
      const target = returnsTo === "grid" ? view.getByTestId("workbook-grid") : opener;
      expect(target).toBeTruthy();
      await waitFor(() => expect(document.activeElement).toBe(target));
      expect(session.snapshot().workbook.sheets).toHaveLength(1);
      expect(session.snapshot().history.undoDepth).toBe(1);
    } finally {await act(async () => {view.unmount(); controller.dispose(); session.dispose();});}
  });
