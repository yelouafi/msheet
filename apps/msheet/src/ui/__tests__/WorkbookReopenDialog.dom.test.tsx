// @vitest-environment jsdom
import {cleanup, fireEvent, render, waitFor} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {useState} from "react";
import {afterEach, expect, it, vi} from "vitest";
import {WorkbookReopenDialog, type WorkbookReopenChoice} from "../WorkbookReopenDialog";
import type {WorkbookLibraryEntry} from "../../browser-persistence/workbook-library";

afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});

const entry = (overrides: Partial<WorkbookLibraryEntry> = {}): WorkbookLibraryEntry =>
  ({id: "plan", name: null, fileName: "Plan.msheet", source: null, size: null, version: 1, createdAt: 0, updatedAt: 0, ...overrides});
const description = (element: HTMLElement) => (element.getAttribute("aria-describedby") ?? "").split(" ").filter(Boolean)
  .map(id => document.getElementById(id)?.textContent);
const buttonNames = (view: ReturnType<typeof render>) => view.getAllByRole("button").map(button => button.textContent);

it("dispatches replace when Replace saved copy is clicked for a name-only match", () => {
  const chosen: WorkbookReopenChoice[] = [];
  const view = render(<WorkbookReopenDialog prompt={{fileName: "Plan.msheet", exact: false, entry: entry()}}
    onChoose={choice => chosen.push(choice)} returnFocusToGrid={() => {}} displayLanguage="en" />);
  expect(view.getAllByRole("button")).toHaveLength(4);
  fireEvent.click(view.getByRole("button", {name: "Replace saved copy"}));
  expect(chosen).toEqual(["replace"]);
});

it.each([
  [true, ["Open saved copy", "Replace saved copy", "Keep both", "Cancel"]],
  [false, ["Keep both", "Replace saved copy", "Open saved copy", "Cancel"]],
])("focuses the default choice, orders choices with Cancel last and states each consequence (exact: %s)", async (exact, names) => {
  const chosen: WorkbookReopenChoice[] = [];
  const view = render(<WorkbookReopenDialog prompt={{fileName: "Plan.msheet", exact, entry: entry()}}
    onChoose={choice => chosen.push(choice)} returnFocusToGrid={() => {}} displayLanguage="en" />);
  const primary = view.getByRole("button", {name: exact ? "Open saved copy" : "Keep both"});
  await waitFor(() => expect(document.activeElement).toBe(primary));
  expect(primary.className).toContain("bg-accent");
  expect(buttonNames(view)).toEqual(names);
  expect(description(view.getByRole("button", {name: "Open saved copy"})))
    .toEqual(["Keep working on the copy saved in this browser. The file is not read."]);
  expect(description(view.getByRole("button", {name: "Replace saved copy"}))).toEqual(["Open the file and remove the saved copy."]);
  expect(description(view.getByRole("button", {name: "Keep both"}))).toEqual(["Open the file as a separate workbook."]);
  expect(description(view.getByRole("button", {name: "Cancel"}))).toEqual([]);
  const replace = view.getByRole("button", {name: "Replace saved copy"});
  expect(replace.className).toContain("border-border-strong"); expect(replace.className).not.toContain("danger");
  expect(view.getByRole("dialog").textContent).toContain(exact ? "“Plan.msheet” is already saved in this browser (last saved "
    : "A workbook from a different file with the same name, “Plan.msheet”, is already saved in this browser (last saved ");
  expect(view.getByRole("dialog").textContent).not.toContain(" as “");
  expect(view.getByRole("dialog").textContent).not.toContain("will be lost");
  await userEvent.setup().keyboard("{Enter}");
  expect(chosen).toEqual([exact ? "open" : "both"]);
});

it.each([true, false])("marks Replace as destructive and ties the loss sentence to it for a saved edit (exact: %s)", exact => {
  const view = render(<WorkbookReopenDialog prompt={{fileName: "Plan.msheet", exact, entry: entry({version: 2})}}
    onChoose={() => {}} returnFocusToGrid={() => {}} displayLanguage="en" />);
  const replace = view.getByRole("button", {name: "Replace saved copy"});
  expect(replace.className).toContain("text-danger"); expect(replace.className).not.toContain("bg-accent");
  expect(description(replace)).toEqual(["Open the file and remove the saved copy.",
    "Changes made to the saved copy in this browser will be lost."]);
  const warnings = view.getAllByText("Changes made to the saved copy in this browser will be lost.");
  expect(warnings).toHaveLength(1);
  expect(warnings[0].closest("li")).toBe(replace.closest("li"));
  const next = view.getByRole("button", {name: exact ? "Keep both" : "Open saved copy"});
  expect(next.closest("li")).not.toBe(replace.closest("li"));
  expect(description(next)).not.toContain("Changes made to the saved copy in this browser will be lost.");
  expect(buttonNames(view)).toHaveLength(4);
  expect(view.getAllByRole("dialog")).toHaveLength(1);
});

it.each([
  ["en", "Budget 2026", "“Plan.msheet” is already saved in this browser as “Budget 2026” (last saved Jan 5, 2026, 2:30 PM)."],
  ["fr", "Budget 2026", "« Plan.msheet » est déjà enregistré dans ce navigateur sous le nom « Budget 2026 » (dernier enregistrement : 5 janv. 2026, 14:30)."],
  ["en", null, "“Plan.msheet” is already saved in this browser (last saved Jan 5, 2026, 2:30 PM)."],
  ["en", "plan", "“Plan.msheet” is already saved in this browser (last saved Jan 5, 2026, 2:30 PM)."],
] as const)("names the saved entry only when its label differs and formats the date without seconds (%s, %s)", (language, name, text) => {
  const view = render(<WorkbookReopenDialog prompt={{fileName: "Plan.msheet", exact: true,
    entry: entry({name, updatedAt: new Date(2026, 0, 5, 14, 30, 45).getTime()})}}
    onChoose={() => {}} returnFocusToGrid={() => {}} displayLanguage={language} />);
  const paragraphs = [...view.getByRole("dialog").querySelectorAll("p")].map(p => p.textContent?.replace(/\u202f/g, " "));
  expect(paragraphs).toContain(text);
});

it.each([["Budget", " this browser as “Budget” (last saved "], [null, " this browser (last saved "]])(
  "names the saved entry %s for a name-only match only when it differs", (name, text) => {
  const view = render(<WorkbookReopenDialog prompt={{fileName: "plan.MSHEET", exact: false, entry: entry({name})}}
    onChoose={() => {}} returnFocusToGrid={() => {}} displayLanguage="en" />);
  expect(view.getByRole("dialog").textContent).toContain(`A workbook from a different file with the same name, “plan.MSHEET”, is already saved in${text}`);
});

it.each(["Escape", "Cancel"])("%s cancels and returns focus to the grid", async method => {
  const chosen: WorkbookReopenChoice[] = [];
  function Host() {
    const [open, setOpen] = useState(true);
    return <><button data-testid="grid">Grid</button>{open ? <WorkbookReopenDialog prompt={{fileName: "Plan.msheet", exact: true,
      entry: {id: "plan", name: null, fileName: "Plan.msheet", source: null, size: null, version: 1, createdAt: 0, updatedAt: 0}}}
      displayLanguage="en" onChoose={choice => {chosen.push(choice); setOpen(false);}}
      returnFocusToGrid={() => document.querySelector<HTMLButtonElement>('[data-testid="grid"]')!.focus()} /> : null}</>;
  }
  const view = render(<Host />);
  await waitFor(() => expect(document.activeElement?.textContent).toBe("Open saved copy"));
  if (method === "Escape") fireEvent.keyDown(document.activeElement!, {key: "Escape"});
  else fireEvent.click(view.getByRole("button", {name: "Cancel"}));
  expect(chosen).toEqual(["cancel"]); expect(view.queryByRole("dialog")).toBeNull();
  await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("grid")));
});

it("uses the workspace modal slot, blocks other dialogs, and cancels back to the unchanged grid without a notice", async () => {
  const {createWorkbookSession} = await import("@msheet/session/runtime");
  const {WorkbookInteractionController} = await import("@msheet/interaction");
  const {WorkbookWorkspace} = await import("../WorkbookWorkspace");
  const {mockGridLayout} = await import("./grid-canvas-dom-test-harness");
  mockGridLayout();
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const chosen: WorkbookReopenChoice[] = [], before = session.snapshot();
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}}
    onOpenFile={async (_file, choose) => {chosen.push(await choose({fileName: "Plan.msheet", exact: true,
      entry: {id: "plan", name: null, fileName: "Plan.msheet", source: null, size: null, version: 1, createdAt: 0, updatedAt: 0}}));}}
    viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  try {
    fireEvent.change(view.getByTestId("workbook-open-file"), {target: {files: [new File(["x"], "Plan.msheet")]}});
    await waitFor(() => expect(document.activeElement?.textContent).toBe("Open saved copy"));
    fireEvent.keyDown(document.activeElement!, {key: "g", ctrlKey: true});
    expect(view.getAllByRole("dialog")).toHaveLength(1);
    expect(view.getByRole("dialog").getAttribute("data-testid")).toBe("workbook-reopen-dialog");
    await userEvent.setup().keyboard("{Escape}");
    await waitFor(() => expect(chosen).toEqual(["cancel"]));
    expect(view.queryByRole("dialog")).toBeNull(); expect(view.queryByTestId("workbook-message-area")).toBeNull();
    expect(session.snapshot()).toBe(before);
    await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("workbook-grid")));
  } finally {view.unmount(); controller.dispose(); session.dispose();}
});

it("New on the pristine workbook closes the library and returns focus to the grid", async () => {
  const {createWorkbookSession} = await import("@msheet/session/runtime");
  const {WorkbookInteractionController} = await import("@msheet/interaction");
  const {WorkbookWorkspace} = await import("../WorkbookWorkspace");
  const {mockGridLayout} = await import("./grid-canvas-dom-test-harness");
  mockGridLayout();
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}}
    onNewWorkbook={async () => {}} library={{activeId: "blank", list: async () => [], open: async () => {}, rename: async () => {}, duplicate: async () => {},
      remove: async () => {}, download: async () => {}, reloadSaved: async () => {}, saveAsNew: async () => {}}}
    viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  try {
    fireEvent.click(view.getByRole("menuitem", {name: "File"}));
    fireEvent.click(view.container.querySelector('[data-command-id="file-workbooks"]')!);
    await waitFor(() => expect(view.getByRole("button", {name: "New workbook"}).hasAttribute("disabled")).toBe(false));
    fireEvent.click(view.getByRole("button", {name: "New workbook"}));
    await waitFor(() => expect(view.queryByRole("dialog")).toBeNull());
    await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("workbook-grid")));
  } finally {view.unmount(); controller.dispose(); session.dispose();}
});

it.each([
  ["en" as const, "Replace saved copy", "Open the file and remove the saved copy and its saved versions."],
  ["fr" as const, "Remplacer la copie enregistrée", "Ouvrir le fichier et supprimer la copie enregistrée et ses versions."],
])("says Replace also deletes the saved copy's version history when it has one (%s)", (language, replace, hint) => {
  const view = render(<WorkbookReopenDialog prompt={{fileName: "Plan.msheet", exact: false, entry: entry(), hasVersions: true}}
    onChoose={() => {}} returnFocusToGrid={() => {}} displayLanguage={language} />);
  expect(description(view.getByRole("button", {name: replace}))).toEqual([hint]);
});
