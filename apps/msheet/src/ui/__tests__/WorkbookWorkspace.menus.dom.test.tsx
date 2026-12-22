// @vitest-environment jsdom
// The title and menu row and Hide menus (docs/ui-shell.md, "Shell layout"): one header holds the name, the menu bar and
// the save state; View > Menus, the command finder, Ctrl/Cmd+Shift+F and the chevrons hide and show it, and the choice
// is an app preference.
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import type {ComponentProps} from "react";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {appMenuItem, runAppMenuCommand, runFinderCommand} from "./workbook-toolbar-test-helpers";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("The workspace must not load the legacy store.");});
afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals(); vi.useRealTimers(); localStorage.clear();});

type Props = Partial<ComponentProps<typeof WorkbookWorkspace>>;
async function mount(props: Props = {}, setup?: (session: WorkbookSession) => unknown, wrap?: (session: WorkbookSession) => WorkbookSession) {
  vi.stubGlobal("PointerEvent", class extends MouseEvent {readonly pointerId: number; constructor(type: string, init: PointerEventInit = {}) {super(type, init); this.pointerId = init.pointerId ?? 1;}});
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 10, settings: {workbookName: "Book1"}}, () => {});
  const controller = new WorkbookInteractionController(session, () => {});
  await setup?.(session);
  const shown = wrap ? wrap(session) : session;
  const element = (next: Props = {}) => <WorkbookWorkspace session={shown} controller={controller} displayLanguage="en" onError={() => {}}
    viewport={{width: 900, height: 400, scrollLeft: 0, scrollTop: 0}} {...props} {...next} />;
  const view = render(element());
  const q = within(view.container);
  return {view, session, q, element,
    row: () => q.queryByTestId("workbook-title-row"),
    grid: () => q.getByTestId("workbook-grid"),
    toolbar: () => q.getByTestId("workbook-command-toolbar"),
    dispose: () => act(async () => {view.unmount(); controller.dispose(); session.dispose();})};
}
type Host = Awaited<ReturnType<typeof mount>>;
const settle = () => act(async () => {});
const menusChecked = (host: Host) => {
  const value = appMenuItem(host.view.container, "view-menus").getAttribute("aria-checked");
  fireEvent.click(host.view.container.querySelector<HTMLElement>('[aria-controls^="app-menu-"][aria-expanded="true"]')!);
  return value;
};
const persisted = () => JSON.parse(localStorage.getItem("msheet-ui-settings") ?? "{}") as Record<string, unknown>;
const shortcut = (target: Element, init: KeyboardEventInit = {ctrlKey: true}) => fireEvent.keyDown(target, {key: "F", shiftKey: true, ...init});

it("puts the name, the menu bar, the save state and Hide menus in one header row", async () => {
  const host = await mount({persistenceState: "saved"});
  try {
    expect(host.view.container.querySelectorAll("header")).toHaveLength(1);
    const row = host.row()!;
    expect(row.tagName).toBe("HEADER");
    const menuBar = within(row).getByRole("menubar");
    expect(menuBar.dataset.testid).toBe("app-menu-bar");
    expect(within(menuBar).getAllByRole("menuitem").map(item => item.textContent)).toEqual(["File", "Edit", "View", "Insert", "Format", "Data"]);
    // Left to right: name, menu bar, save state, Hide menus.
    const order = ["workbook-name", "app-menu-bar", "workbook-save-state", "workbook-hide-menus"].map(id => within(row).getByTestId(id));
    for (let index = 1; index < order.length; index++) {
      expect(order[index - 1]!.compareDocumentPosition(order[index]!) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy();
    }
    expect(within(row).getByTestId("workbook-name").textContent).toBe("Book1");
    expect(within(row).getByTestId("workbook-save-state").textContent).toBe("Saved in this browser");
    expect(within(row).getByTestId("workbook-hide-menus").getAttribute("aria-label")).toBe("Hide menus");
    // The toolbar is the next row; it has no Show menus while the menus show.
    expect(row.nextElementSibling).toBe(host.toolbar());
    expect(within(host.toolbar()).queryByTestId("workbook-show-menus")).toBeNull();
    expect(menusChecked(host)).toBe("true");
  } finally {await host.dispose();}
});

it("hides and shows the row from View > Menus and the command finder, persisting the preference", async () => {
  const host = await mount();
  try {
    const before = host.session.snapshot();
    runAppMenuCommand(host.view.container, "view-menus"); await settle();
    expect(host.row()).toBeNull();
    expect(host.view.container.querySelector('[role="menubar"]')).toBeNull();
    expect(host.view.container.querySelectorAll("header")).toHaveLength(0);
    // The toolbar is the top row, with Show menus at its right edge after Find and the command finder.
    expect(host.view.getByTestId("workbook-workspace").firstElementChild).toBe(host.toolbar());
    const trailing = Array.from(host.toolbar().querySelectorAll<HTMLElement>("button:not([hidden])")).slice(-3).map(button => button.getAttribute("aria-label"));
    expect(trailing).toEqual(["Find", "Search commands", "Show menus"]);
    expect(document.activeElement).toBe(host.grid());
    expect(persisted()).toMatchObject({showMenus: false});
    // The finder still reaches the command, labelled and checked as in the menu.
    expect(await runFinderCommand(host.view.container, "view-menus")).toContain("Menus");
    await settle();
    expect(host.row()).not.toBeNull();
    expect(within(host.toolbar()).queryByTestId("workbook-show-menus")).toBeNull();
    expect(menusChecked(host)).toBe("true");
    expect(persisted()).toMatchObject({showMenus: true});
    expect(document.activeElement).toBe(host.grid());
    // A view preference only: the workbook and its history are untouched.
    expect(host.session.snapshot().workbook).toBe(before.workbook);
    expect(host.session.snapshot().history).toEqual(before.history);
  } finally {await host.dispose();}
});

it("toggles with Ctrl+Shift+F and Cmd+Shift+F, and the chevrons hide and show with focus on the grid", async () => {
  const host = await mount();
  try {
    act(() => host.grid().focus());
    shortcut(host.grid()); await settle();
    expect(host.row()).toBeNull();
    shortcut(host.grid(), {metaKey: true}); await settle();
    expect(host.row()).not.toBeNull();
    // Focus inside the row moves to the grid before the row goes away.
    const hide = within(host.row()!).getByTestId("workbook-hide-menus");
    act(() => hide.focus());
    fireEvent.click(hide); await settle();
    expect(host.row()).toBeNull();
    expect(document.activeElement).toBe(host.grid());
    const show = within(host.toolbar()).getByTestId("workbook-show-menus");
    expect(show.getAttribute("aria-label")).toBe("Show menus");
    act(() => show.focus());
    fireEvent.click(show); await settle();
    expect(host.row()).not.toBeNull();
    expect(document.activeElement).toBe(host.grid());
    // The shortcut from a menu bar trigger: the row (holding focus) goes, focus lands on the grid.
    const trigger = host.view.container.querySelector<HTMLElement>('[aria-controls="app-menu-view"]')!;
    act(() => trigger.focus());
    shortcut(trigger); await settle();
    expect(host.row()).toBeNull();
    expect(document.activeElement).toBe(host.grid());
  } finally {await host.dispose();}
});

it("keeps Show menus in the toolbar's arrow-key order, after the command finder", async () => {
  localStorage.setItem("msheet-ui-settings", JSON.stringify({showMenus: false}));
  const host = await mount();
  try {
    const finder = within(host.toolbar()).getByTestId("workbook-command-finder-open"), show = within(host.toolbar()).getByTestId("workbook-show-menus");
    act(() => finder.focus());
    fireEvent.keyDown(finder, {key: "ArrowRight"});
    expect(document.activeElement).toBe(show);
    fireEvent.keyDown(show, {key: "ArrowLeft"});
    expect(document.activeElement).toBe(finder);
    fireEvent.keyDown(finder, {key: "End"});
    expect(document.activeElement).toBe(show);
  } finally {await host.dispose();}
});

it("restores the persisted choice on remount, and shows the menus for an invalid stored value", async () => {
  localStorage.setItem("msheet-ui-settings", JSON.stringify({showMenus: false, showFormulaBar: true}));
  let host = await mount();
  try {
    expect(host.row()).toBeNull();
    expect(within(host.toolbar()).getByTestId("workbook-show-menus")).toBeTruthy();
    fireEvent.click(within(host.toolbar()).getByTestId("workbook-show-menus")); await settle();
    expect(persisted()).toMatchObject({showMenus: true, showFormulaBar: true});
    runAppMenuCommand(host.view.container, "view-menus"); await settle();
    expect(persisted()).toMatchObject({showMenus: false});
  } finally {await host.dispose();}
  host = await mount();
  try {expect(host.row()).toBeNull();} finally {await host.dispose();}
  localStorage.setItem("msheet-ui-settings", JSON.stringify({showMenus: "no"}));
  host = await mount();
  try {
    expect(host.row()).not.toBeNull();
    expect(menusChecked(host)).toBe("true");
  } finally {await host.dispose();}
});

it("is disabled while a cell is being edited", async () => {
  const host = await mount();
  try {
    await act(async () => {host.session.beginEdit("draft");});
    expect((appMenuItem(host.view.container, "view-menus") as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(host.view.container.querySelector<HTMLElement>('[aria-controls="app-menu-view"]')!);
    expect((within(host.row()!).getByTestId("workbook-hide-menus") as HTMLButtonElement).disabled).toBe(true);
    shortcut(host.grid()); await settle();
    expect(host.row()).not.toBeNull();
    expect(host.session.snapshot().editing?.input).toBe("draft");
  } finally {await host.dispose();}
});

it("commits a workbook-name draft before hiding, and keeps the row with its error and draft when the name is rejected", async () => {
  const onSave = vi.fn(async () => true), onSaveGesture = vi.fn();
  const host = await mount({onSave, onSaveGesture});
  try {
    const rename = (name: string) => {
      fireEvent.click(within(host.row()!).getByTestId("workbook-name"));
      fireEvent.change(within(host.row()!).getByTestId("workbook-name-input"), {target: {value: name}});
    };
    // "Sheet1" names a worksheet: the session rejects it.
    rename("Sheet1");
    runAppMenuCommand(host.view.container, "view-menus");
    await waitFor(() => expect(within(host.row()!).getByRole("alert").textContent).toContain("conflicts"));
    expect((within(host.row()!).getByTestId("workbook-name-input") as HTMLInputElement).value).toBe("Sheet1");
    expect(host.session.snapshot().workbook.settings.workbookName).toBe("Book1");
    expect(persisted().showMenus).not.toBe(false);
    // A valid draft commits, then the row hides.
    fireEvent.change(within(host.row()!).getByTestId("workbook-name-input"), {target: {value: "Budget"}});
    runAppMenuCommand(host.view.container, "view-menus");
    await waitFor(() => expect(host.row()).toBeNull());
    expect(host.session.snapshot().workbook.settings.workbookName).toBe("Budget");
    expect(document.activeElement).toBe(host.grid());
    // The row is gone: Save has no name draft left to commit.
    fireEvent.keyDown(host.grid(), {key: "s", ctrlKey: true}); await settle();
    expect(onSaveGesture.mock.calls).toEqual([[false]]);
    expect(onSave).toHaveBeenCalledTimes(1);
    fireEvent.click(within(host.toolbar()).getByTestId("workbook-show-menus")); await settle();
    expect(within(host.row()!).getByTestId("workbook-name").textContent).toBe("Budget");
  } finally {await host.dispose();}
});

it("anchors Row outline from the finder to Show menus while the menus are hidden", async () => {
  localStorage.setItem("msheet-ui-settings", JSON.stringify({showMenus: false}));
  const host = await mount({}, async session => {
    session.goTo("A2:J3"); await session.execute({kind: "session.groupSelection", axis: "row", operation: "group"});
  });
  try {
    const rects: Record<string, DOMRect> = {
      "workbook-show-menus": DOMRect.fromRect({x: 700, y: 6, width: 28, height: 26}),
      "workbook-command-finder-open": DOMRect.fromRect({x: 660, y: 6, width: 28, height: 26}),
    };
    vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function(this: HTMLElement) {
      return rects[this.dataset.testid ?? ""] ?? DOMRect.fromRect({x: 0, y: 0, width: 0, height: 0});
    });
    await runFinderCommand(host.view.container, "outline-rows");
    const popover = await waitFor(() => within(document.body).getByTestId("workbook-outline-popover-row-panel"));
    await waitFor(() => expect([popover.style.left, popover.style.top]).toEqual(["700px", "36px"]));
  } finally {await host.dispose();}
});

it("keeps a save failure's Retry in the banner and flags the failure next to Show menus while the menus are hidden", async () => {
  localStorage.setItem("msheet-ui-settings", JSON.stringify({showMenus: false}));
  const onRetrySave = vi.fn();
  const host = await mount({persistenceState: "error", onRetrySave});
  try {
    const banner = host.view.getByTestId("workbook-save-failure");
    expect(within(banner).getAllByRole("button", {name: "Retry save"})).toHaveLength(1);
    expect(host.view.getAllByRole("button", {name: "Retry save"})).toHaveLength(1);
    expect(host.view.queryByTestId("workbook-header-retry-save")).toBeNull();
    const warning = within(host.toolbar()).getByTestId("workbook-save-warning");
    expect([warning.getAttribute("aria-label"), warning.getAttribute("aria-description")]).toEqual(["Save failed",
      "This workbook is stored in this browser on this device. Use File > Save as… to keep a file on disk."]);
    expect(warning.nextElementSibling).toBe(within(host.toolbar()).getByTestId("workbook-show-menus"));
    // Other states show nothing there.
    host.view.rerender(host.element({persistenceState: "saving", onRetrySave}));
    expect(within(host.toolbar()).queryByTestId("workbook-save-warning")).toBeNull();
    host.view.rerender(host.element({persistenceState: "saved", onRetrySave}));
    expect(within(host.toolbar()).queryByTestId("workbook-save-warning")).toBeNull();
    host.view.rerender(host.element({persistenceState: "saved", onRetrySave, fileLink: {name: "Plan.msheet", upToDate: true}}));
    expect(within(host.toolbar()).queryByTestId("workbook-save-warning")).toBeNull();
    // A linked file behind the browser copy is flagged, with the header's text and tooltip.
    host.view.rerender(host.element({persistenceState: "saved", onRetrySave, fileLink: {name: "Plan.msheet", upToDate: false}}));
    const behind = within(host.toolbar()).getByTestId("workbook-save-warning");
    expect([behind.getAttribute("aria-label"), behind.getAttribute("aria-description")]).toEqual(["Not saved to Plan.msheet yet",
      "Saved in this browser. Press Ctrl+S to save to Plan.msheet."]);
    // Clicking it shows the menus, where the save state explains itself.
    fireEvent.click(behind); await settle();
    expect(within(host.row()!).getByTestId("workbook-save-state").textContent).toBe("Not saved to Plan.msheet yet");
    expect(within(host.toolbar()).queryByTestId("workbook-save-warning")).toBeNull();
    expect(document.activeElement).toBe(host.grid());
  } finally {await host.dispose();}
});

it("shows the banner's Retry once a confirmation over the save failure times out, with no header Retry while hidden", async () => {
  localStorage.setItem("msheet-ui-settings", JSON.stringify({showMenus: false}));
  const onRetrySave = vi.fn();
  const saveToNewFile = vi.fn(async () => ({fileName: "Rescue.msheet", linked: false}));
  const host = await mount({persistenceState: "error", onRetrySave, saveToNewFile, onSaveCopy: vi.fn(async () => {})});
  try {
    fireEvent.keyDown(host.grid(), {key: "s", ctrlKey: true, shiftKey: true});
    const dialog = await within(document.body).findByTestId("workbook-save-as-dialog");
    vi.useFakeTimers({toFake: ["setTimeout", "clearTimeout", "Date"]});
    await act(async () => {fireEvent.click(within(dialog).getByTestId("workbook-save-as-download"));});
    await act(async () => {});
    const area = () => host.view.getByTestId("workbook-message-area");
    expect(area().dataset.tier).toBe("confirmation");
    expect(host.view.getByTestId("workbook-file-saved-copy")).toBeTruthy();
    // The failure waits behind the confirmation: with the menus shown the header would offer Retry.
    expect(host.view.queryByTestId("workbook-header-retry-save")).toBeNull();
    await act(async () => {vi.advanceTimersByTime(5_000);});
    expect(area().dataset.tier).toBe("saveFailure");
    const retry = within(host.view.getByTestId("workbook-save-failure")).getAllByRole("button", {name: "Retry save"});
    expect(retry).toHaveLength(1);
    expect(host.view.queryByTestId("workbook-header-retry-save")).toBeNull();
    fireEvent.click(retry[0]!);
    expect(onRetrySave).toHaveBeenCalledTimes(1);
  } finally {vi.useRealTimers(); await host.dispose();}
});

it("renames in the row at the name's width, with Enter committing and Escape cancelling", async () => {
  const host = await mount();
  try {
    let nameWidth = 87;
    vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function(this: HTMLElement) {
      return DOMRect.fromRect({x: 0, y: 0, width: this.dataset.testid === "workbook-name" ? nameWidth : 0, height: 0});
    });
    const row = () => within(host.row()!);
    const open = () => {fireEvent.click(row().getByTestId("workbook-name")); return row().getByTestId("workbook-name-input") as HTMLInputElement;};
    // The field opens at the name's width, kept between 120px and 200px, so the menu bar does not move.
    let input = open();
    expect(input.style.width).toBe("120px");
    fireEvent.keyDown(input, {key: "Escape"});
    nameWidth = 163;
    input = open();
    expect(input.style.width).toBe("163px");
    fireEvent.change(input, {target: {value: "Draft"}});
    fireEvent.keyDown(input, {key: "Escape"});
    expect(row().queryByTestId("workbook-name-input")).toBeNull();
    expect(row().getByTestId("workbook-name").textContent).toBe("Book1");
    expect(host.session.snapshot().workbook.settings.workbookName).toBe("Book1");
    nameWidth = 260;
    input = open();
    expect(input.style.width).toBe("200px");
    fireEvent.change(input, {target: {value: "Quarterly plan"}});
    fireEvent.keyDown(input, {key: "Enter"});
    await waitFor(() => expect(row().queryByTestId("workbook-name-input")).toBeNull());
    expect(row().getByTestId("workbook-name").textContent).toBe("Quarterly plan");
    expect(host.session.snapshot().workbook.settings.workbookName).toBe("Quarterly plan");
    expect(row().getByRole("menubar")).toBeTruthy();
  } finally {await host.dispose();}
});

it("leaves focus in the command finder when a held rename commits after Hide menus", async () => {
  let release!: () => void;
  const gate = new Promise<void>(resolve => {release = resolve;});
  const host = await mount({}, undefined, session => ({...session, execute: async command => {
    if (command.kind === "workbook.setSettings") await gate;
    return session.execute(command);
  }}));
  try {
    fireEvent.click(within(host.row()!).getByTestId("workbook-name"));
    fireEvent.change(within(host.row()!).getByTestId("workbook-name-input"), {target: {value: "Plan"}});
    fireEvent.click(within(host.row()!).getByTestId("workbook-hide-menus"));
    fireEvent.click(within(host.toolbar()).getByTestId("workbook-command-finder-open"));
    const finder = await waitFor(() => within(document.body).getByRole("dialog", {name: "Command finder"}));
    const input = within(finder).getByTestId("command-finder-input");
    await waitFor(() => expect(document.activeElement).toBe(input));
    await act(async () => {release(); await gate;});
    await settle();
    await act(async () => {await new Promise(resolve => requestAnimationFrame(resolve));});
    expect(host.session.snapshot().workbook.settings.workbookName).toBe("Plan");
    // The finder keeps focus (keys typed now go to it, not the grid) and the row stays.
    expect(within(document.body).getByRole("dialog", {name: "Command finder"})).toBe(finder);
    expect(finder.contains(document.activeElement)).toBe(true);
    expect(host.row()).not.toBeNull();
    expect(host.session.snapshot().editing).toBeNull();
  } finally {await host.dispose();}
});

it("closes a popover anchored to Show menus when the menus are shown", async () => {
  localStorage.setItem("msheet-ui-settings", JSON.stringify({showMenus: false}));
  const host = await mount({}, async session => {
    session.goTo("A2:J3"); await session.execute({kind: "session.groupSelection", axis: "row", operation: "group"});
  });
  try {
    await runFinderCommand(host.view.container, "outline-rows");
    await waitFor(() => within(document.body).getByRole("dialog", {name: "Row outline"}));
    fireEvent.click(within(host.toolbar()).getByTestId("workbook-show-menus")); await settle();
    expect(host.row()).not.toBeNull();
    expect(within(document.body).queryByRole("dialog", {name: "Row outline"})).toBeNull();
  } finally {await host.dispose();}
});

it("keeps the menus hidden from the save warning and Show menus during a cell edit", async () => {
  localStorage.setItem("msheet-ui-settings", JSON.stringify({showMenus: false}));
  const host = await mount({persistenceState: "error", onRetrySave: () => {}});
  try {
    await act(async () => {host.session.beginEdit("draft");});
    const warning = within(host.toolbar()).getByTestId("workbook-save-warning"), show = within(host.toolbar()).getByTestId("workbook-show-menus");
    expect((show as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(warning); fireEvent.click(show); await settle();
    expect(host.row()).toBeNull();
    expect(host.session.snapshot().editing?.input).toBe("draft");
    expect(persisted().showMenus).toBe(false);
  } finally {await host.dispose();}
});

it("anchors a menu popover past a menu trigger hidden by CSS", async () => {
  const host = await mount({}, async session => {
    session.goTo("A2:J3"); await session.execute({kind: "session.groupSelection", axis: "row", operation: "group"});
  });
  try {
    const rect = (x: number) => DOMRect.fromRect({x, y: 6, width: 28, height: 26});
    const rects: Record<string, DOMRect> = {"workbook-command-finder-open": rect(660)};
    const data = host.view.container.querySelector<HTMLElement>('[aria-controls="app-menu-data"]')!;
    vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function(this: HTMLElement) {
      return this === data ? rect(300) : rects[this.dataset.testid ?? ""] ?? DOMRect.fromRect({x: 0, y: 0, width: 0, height: 0});
    });
    // The Data trigger is display:none: it has no layout boxes; every other element is laid out.
    vi.spyOn(HTMLElement.prototype, "getClientRects").mockImplementation(function(this: HTMLElement) {
      return (this === data ? [] : [rect(0)]) as unknown as DOMRectList;
    });
    await runFinderCommand(host.view.container, "outline-rows");
    const popover = await waitFor(() => within(document.body).getByTestId("workbook-outline-popover-row-panel"));
    await waitFor(() => expect([popover.style.left, popover.style.top]).toEqual(["660px", "36px"]));
  } finally {await host.dispose();}
});
