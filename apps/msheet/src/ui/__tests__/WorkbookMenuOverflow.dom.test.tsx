// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {AppMenuBarContent, type AppMenuCommand, type AppMenuItemSource, type AppMenuSourceItem} from "../AppMenuBarContent";
import {WorkbookIdentityHeader} from "../WorkbookIdentityHeader";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import type {WorkbookLibraryControls} from "../WorkbookLibraryDialog";
import {getUiStrings} from "../ui-messages";
import {runFinderCommand} from "./workbook-toolbar-test-helpers";

afterEach(() => {cleanup(); vi.restoreAllMocks(); vi.unstubAllGlobals(); localStorage.clear();});

const all = ["File", "Edit", "View", "Insert", "Format", "Data"];
const widths: Record<string, number> = {
  File: 40, Edit: 42, View: 48, Insert: 56, Format: 60, Data: 60,
  Fichier: 55, Édition: 60, Affichage: 75, Insertion: 72, Données: 68,
  "More menus": 32, "Plus de menus": 32,
};
const rowButtons = (bar: Element) => Array.from(bar.querySelectorAll<HTMLButtonElement>(":scope > div > button"));
const label = (button: HTMLButtonElement) => button.getAttribute("aria-label") ?? button.textContent ?? "";
const triggerList = (bar: Element) => rowButtons(bar).map(label);
const key = (target: Element, value: string) => fireEvent.keyDown(target, {key: value});

function mockTitleLayout(initial: number) {
  let width = initial;
  let observed: Set<string> | undefined;
  const observers = new Set<() => void>();
  vi.stubGlobal("ResizeObserver", class {
    constructor(private notify: () => void) {}
    observe(element: Element) {if (element.hasAttribute("data-identity-line")) observers.add(this.notify);}
    disconnect() {observers.delete(this.notify);}
  });
  vi.spyOn(HTMLElement.prototype, "clientWidth", "get").mockImplementation(function(this: HTMLElement) {
    if (!this.hasAttribute("data-identity-line")) return 0;
    if (observed) observed.add(triggerList(this.querySelector('[role="menubar"]')!).join(", "));
    return width;
  });
  const computed = window.getComputedStyle.bind(window);
  vi.spyOn(window, "getComputedStyle").mockImplementation((element, pseudo) => {
    const style = computed(element, pseudo);
    if (element.hasAttribute("data-identity-line")) Object.defineProperty(style, "columnGap", {value: "8px"});
    return style;
  });
  vi.spyOn(HTMLElement.prototype, "scrollWidth", "get").mockImplementation(function(this: HTMLElement) {
    return this.dataset.testid === "workbook-name" ? 180 : this.dataset.testid === "workbook-save-state" ? 160 : 0;
  });
  const boxes = (element: HTMLElement) => {
    const row = element.closest("[data-identity-line]")!;
    const laidOut = rowButtons(row.querySelector('[role="menubar"]')!);
    const menus = laidOut.reduce((sum, button) => sum + widths[label(button)]!, 0);
    const room = width - menus - 52 - 8 * (row.children.length - 1)
      - (row.querySelector('[data-testid="workbook-header-retry-save"]') ? 72 : 0);
    // The save label gives way first. When the current menus leave too little space for both floors, the
    // name takes the remaining space instead of borrowing room from any trigger.
    const tight = row.hasAttribute("data-menu-tight");
    const name = Math.min(180, Math.max(tight ? 0 : 96, room - 80, tight && room < 96 ? room : 0));
    const save = Math.min(160, Math.max(tight ? 0 : 80, room - name));
    return {name, save};
  };
  const original = HTMLElement.prototype.getBoundingClientRect;
  vi.spyOn(HTMLElement.prototype, "getBoundingClientRect").mockImplementation(function(this: HTMLElement) {
    if (this.matches("[data-identity-line] > span[aria-hidden]:first-child")) return DOMRect.fromRect({width: 24});
    switch (this.dataset.testid) {
      case "workbook-name": return DOMRect.fromRect({width: boxes(this).name});
      case "workbook-save-state": return DOMRect.fromRect({width: boxes(this).save});
      case "workbook-hide-menus": return DOMRect.fromRect({width: 28});
      case "workbook-header-retry-save": return DOMRect.fromRect({width: 72});
      case "app-menu-more": return DOMRect.fromRect({x: 270, y: 6, width: 32, height: 26});
      case "workbook-toolbar-borders": return DOMRect.fromRect({x: 150, y: 40, width: 28, height: 26});
    }
    if (this.matches('[role="menubar"] > div > button')) {
      const name = label(this as HTMLButtonElement);
      return DOMRect.fromRect({x: name === "Data" ? 300 : 0, y: 6, width: widths[name], height: 26});
    }
    return original.call(this);
  });
  return {
    resize(next: number, beforeCommit?: () => void) {
      act(() => {width = next; for (const observer of observers) observer(); beforeCommit?.();});
    },
    prefixesDuring(action: () => void) {
      observed = new Set();
      try {action(); return [...observed];} finally {observed = undefined;}
    },
  };
}

function mountBar(width: number, commands?: AppMenuCommand[], sources?: ReadonlyMap<string, AppMenuItemSource>, onOpenChange?: (open: boolean) => void) {
  const layout = mockTitleLayout(width);
  const session = createWorkbookSession({rows: 10, cols: 10, settings: {workbookName: "Quarterly operating forecast"}}, () => {});
  const element = (language: "en" | "fr" = "en", retry = false) =>
    <WorkbookIdentityHeader session={session} displayLanguage={language} onError={() => {}} persistenceState={retry ? "error" : "saved"}
      onRetrySave={retry ? () => {} : undefined} onHideMenus={() => {}}
      menuBar={<AppMenuBarContent t={getUiStrings(language).t} sources={sources} commands={commands ?? []} onOpenChange={onOpenChange} />} />;
  const view = render(element());
  const bar = view.getByRole("menubar");
  return {view, bar, layout, element, triggers: () => triggerList(bar), trigger: (name: string) => within(bar).getByRole("menuitem", {name}),
    dispose: () => {view.unmount(); session.dispose();}};
}

it("truncates save before name, then collapses Data through File and restores the full row without oscillation", () => {
  const host = mountBar(800);
  try {
    const textWidths = () => ["workbook-name", "workbook-save-state"].map(id => host.view.getByTestId(id).getBoundingClientRect().width);
    expect(host.triggers()).toEqual(all);
    expect(textWidths()).toEqual([180, 160]);
    host.layout.resize(700);
    expect(textWidths()).toEqual([180, 122]);
    expect(host.triggers()).toEqual(all);
    host.layout.resize(610);
    expect(textWidths()).toEqual([132, 80]);
    expect(host.triggers()).toEqual(all);
    host.layout.resize(574);
    expect(textWidths()).toEqual([96, 80]);
    expect(host.triggers()).toEqual(all);
    const steps = [
      [573, ["File", "Edit", "View", "Insert", "Format", "More menus"]],
      [545, ["File", "Edit", "View", "Insert", "More menus"]],
      [485, ["File", "Edit", "View", "More menus"]],
      [429, ["File", "Edit", "More menus"]],
      [381, ["File", "More menus"]],
      [339, ["More menus"]],
      [290, ["More menus"]],
    ] as const;
    for (const [width, shown] of steps) {
      host.layout.resize(width);
      expect(host.triggers()).toEqual(shown);
      host.layout.resize(width);
      expect(host.triggers()).toEqual(shown);
    }
    expect(textWidths()).toEqual([86, 80]);
    host.layout.resize(574);
    expect(host.triggers()).toEqual(all);
    expect(host.view.queryByTestId("app-menu-more")).toBeNull();
  } finally {host.dispose();}
});

it("renders all six categories at zero layout width", () => {
  const host = mountBar(0);
  try {
    expect(host.triggers()).toEqual(all);
    expect(host.view.queryByTestId("app-menu-more")).toBeNull();
  } finally {host.dispose();}
});

it("remeasures English and French at the same width on every label change", () => {
  const host = mountBar(430);
  try {
    expect(host.triggers()).toEqual(["File", "Edit", "View", "More menus"]);
    host.view.rerender(host.element("fr"));
    expect(host.triggers()).toEqual(["Fichier", "Édition", "Plus de menus"]);
    host.view.rerender(host.element("en"));
    expect(host.triggers()).toEqual(["File", "Edit", "View", "More menus"]);
    host.view.unmount();
    const fresh = render(host.element("fr"));
    try {expect(triggerList(fresh.getByRole("menubar"))).toEqual(["Fichier", "Édition", "Plus de menus"]);}
    finally {fresh.unmount();}
  } finally {host.dispose();}
});

it("reserves retry space and preserves the save failure's text, detail and danger color", () => {
  const host = mountBar(610);
  try {
    expect(host.triggers()).toEqual(all);
    host.view.rerender(host.element("en", true));
    expect(host.triggers()).toEqual(["File", "Edit", "View", "Insert", "More menus"]);
    expect(host.view.getByTestId("workbook-header-retry-save").textContent).toBe("Retry save");
    const status = host.view.getByRole("status");
    expect(status.textContent?.trim()).toBe("Save failed");
    expect(status.title).toBe("Save failed\nThis workbook is stored in this browser on this device. Use File > Save as… to keep a file on disk.");
    expect(status.closest(".text-danger")).not.toBeNull();
  } finally {host.dispose();}
});

it("opens rename at the 96px boundary and keeps the menu prefix while typing", () => {
  const host = mountBar(430);
  try {
    fireEvent.click(host.view.getByTestId("workbook-name"));
    const input = host.view.getByTestId("workbook-name-input") as HTMLInputElement;
    expect(input.style.width).toBe("96px");
    fireEvent.change(input, {target: {value: "Quarterly operating forecast for the next two years"}});
    host.layout.resize(430);
    expect(host.triggers()).toEqual(["File", "Edit", "View", "More menus"]);
    key(input, "Escape");
    expect(host.view.getByTestId("workbook-name").textContent).toBe("Quarterly operating forecast");
  } finally {host.dispose();}
});

it("roves between visible open menus and More, with submenu keys and Escape handled at their own level", async () => {
  const commands = [
    {id: "file-save", label: "Save", enabled: true, run() {}},
    {id: "view-gridlines", label: "Gridlines", enabled: true, run() {}},
    {id: "create-filter", label: "Create filter", enabled: true, run() {}},
  ];
  const host = mountBar(430, commands);
  try {
    key(host.trigger("View"), "ArrowDown");
    expect(host.view.getByRole("menu", {name: "View"})).not.toBeNull();
    key(document.activeElement!, "ArrowRight");
    expect(document.activeElement).toBe(host.view.getByRole("menuitem", {name: "Gridlines"}));
    key(document.activeElement!, "ArrowRight");
    const more = host.trigger("More menus");
    expect(document.activeElement).toBe(more);
    expect(host.view.getByRole("menu", {name: "More menus"})).not.toBeNull();
    key(more, "ArrowRight");
    const file = host.view.getByRole("menu", {name: "File"});
    expect(document.activeElement).toBe(within(file).getByRole("menuitem", {name: "Save"}));
    key(document.activeElement!, "ArrowLeft");
    const overflow = host.view.getByRole("menu", {name: "More menus"});
    expect(document.activeElement).toBe(more);
    key(more, "Enter");
    expect(document.activeElement).toBe(within(overflow).getByRole("menuitem", {name: "Insert"}));
    const hovered = within(overflow).getByRole("menuitem", {name: "Insert"});
    fireEvent.mouseEnter(hovered);
    expect(host.view.getByRole("menu", {name: "Insert"})).not.toBeNull();
    key(hovered, "ArrowLeft");
    expect(host.view.getByRole("menu", {name: "View"})).not.toBeNull();

    fireEvent.pointerEnter(more);
    expect(host.view.getByRole("menu", {name: "More menus"})).not.toBeNull();
    key(more, " ");
    const data = host.view.getByTestId("app-menu-more-data");
    data.focus();
    key(data, "ArrowRight");
    const leaf = host.view.getByRole("menuitem", {name: "Create filter"});
    expect(document.activeElement).toBe(leaf);
    key(leaf, "ArrowLeft");
    expect(document.activeElement).toBe(data);
    expect(host.view.queryByRole("menu", {name: "Data"})).toBeNull();
    key(data, "ArrowRight");
    key(document.activeElement!, "ArrowRight");
    expect(host.view.getByRole("menu", {name: "File"})).not.toBeNull();
    fireEvent.pointerEnter(more);
    key(more, "ArrowDown");
    const reopenedData = host.view.getByTestId("app-menu-more-data");
    reopenedData.focus();
    key(reopenedData, "ArrowRight");
    key(document.activeElement!, "Escape");
    expect(host.view.queryByRole("menu", {name: "Data"})).toBeNull();
    expect(document.activeElement).toBe(reopenedData);
    key(reopenedData, "Escape");
    expect(host.view.queryByRole("menu", {name: "More menus"})).toBeNull();
    await waitFor(() => expect(document.activeElement).toBe(more));
  } finally {host.dispose();}
});

it("moves focus from a collapsed trigger to More and leaves only-More roving in place", () => {
  const host = mountBar(800);
  try {
    host.trigger("Data").focus();
    host.layout.resize(330);
    const more = host.trigger("More menus");
    expect(host.triggers()).toEqual(["More menus"]);
    expect(document.activeElement).toBe(more);
    key(more, "ArrowDown");
    const menu = host.view.getByRole("menu", {name: "More menus"});
    const file = within(menu).getByRole("menuitem", {name: "File"});
    expect(document.activeElement).toBe(file);
    key(more, "ArrowLeft");
    key(more, "ArrowRight");
    key(file, "ArrowLeft");
    expect(document.activeElement).toBe(file);
    expect(host.view.getByRole("menu", {name: "More menus"})).toBe(menu);
  } finally {host.dispose();}
});

it("opens closed More with Space and focuses its first category", () => {
  const host = mountBar(430);
  try {
    const more = host.trigger("More menus");
    more.focus();
    expect(more.getAttribute("aria-expanded")).toBe("false");
    expect(host.view.queryByRole("menu")).toBeNull();
    key(more, " ");
    const menu = host.view.getByRole("menu", {name: "More menus"});
    expect(within(menu).getAllByRole("menuitem").map(item => item.textContent)).toEqual(["Insert", "Format", "Data"]);
    expect(document.activeElement).toBe(within(menu).getByRole("menuitem", {name: "Insert"}));
  } finally {host.dispose();}
});

it("retains the mounted Data menu when its trigger opens before a queued narrow resize commits", () => {
  let open = false;
  const host = mountBar(800, [], undefined, value => {open = value;});
  try {
    const data = host.trigger("Data");
    host.layout.resize(430, () => data.click());
    expect(open).toBe(true);
    expect(host.triggers()).toEqual(all);
    expect(data.getAttribute("aria-expanded")).toBe("true");
    expect(document.getElementById(data.getAttribute("aria-controls")!)).toBe(host.view.getByRole("menu", {name: "Data"}));
    fireEvent.click(data);
    expect(host.triggers()).toEqual(["File", "Edit", "View", "More menus"]);
  } finally {host.dispose();}
});

it("freezes a category and More during resize and refits from natural name width on close", () => {
  const host = mountBar(430);
  try {
    fireEvent.click(host.trigger("View"));
    host.layout.resize(337);
    expect(host.triggers()).toEqual(["File", "Edit", "View", "More menus"]);
    expect(host.view.getByRole("menu", {name: "View"})).not.toBeNull();
    expect(host.view.getByTestId("workbook-name").getBoundingClientRect().width).toBe(83);
    const prefixes = host.layout.prefixesDuring(() => fireEvent.click(host.trigger("View")));
    // The first fit must remove File too. Using the flexed name leaves File until a second layout pass.
    expect(prefixes).toEqual(["File, Edit, View, More menus", "More menus"]);
    expect(host.view.queryByRole("menu", {name: "View"})).toBeNull();
    expect(host.triggers()).toEqual(["More menus"]);
    fireEvent.click(host.trigger("More menus"));
    fireEvent.click(host.view.getByTestId("app-menu-more-file"), {detail: 1});
    host.layout.resize(800);
    expect(host.triggers()).toEqual(["More menus"]);
    expect(host.view.getByRole("menu", {name: "File"})).not.toBeNull();
    fireEvent.click(host.trigger("More menus"));
    expect(host.triggers()).toEqual(all);
  } finally {host.dispose();}
});

it("shares command state and focus with the visible category and runs the same command from its submenu", () => {
  const actions: string[] = [];
  const returned = document.createElement("button");
  document.body.append(returned);
  const host = mountBar(800, [
    {id: "view-gridlines", label: "Gridlines", enabled: true, checked: true, shortcut: "Ctrl+G", run() {actions.push("hide gridlines"); returned.focus();}},
    {id: "view-formula-bar", label: "Formula bar", enabled: false, checked: false, disabledReason: "Finish the cell edit", run() {}},
    {id: "view-normal", label: "Normal", enabled: true, checked: true, radioGroup: "view-mode", run() {}},
    {id: "view-page-layout", label: "Page layout", enabled: true, checked: false, radioGroup: "view-mode", run() {}},
  ]);
  const expand = (testId: string) => fireEvent.click(host.view.getByTestId(testId), {detail: 1});
  const inspect = () => {
    expand("app-menu-submenu-view-view-mode");
    const modes = within(host.view.getByTestId("app-menu-submenu-view-view-mode-menu")).getAllByRole("menuitemradio");
    expect(modes.map(item => [item.textContent, item.getAttribute("aria-checked"), item.getAttribute("aria-setsize")]))
      .toEqual([["Normal", "true", "2"], ["Page layout", "false", "2"]]);
    expand("app-menu-submenu-view-show");
    const settings = within(host.view.getByTestId("app-menu-submenu-view-show-menu")).getAllByRole<HTMLButtonElement>("menuitemcheckbox");
    expect(settings.map(item => [item.textContent, item.getAttribute("aria-checked"), item.disabled, item.title]))
      .toEqual([["Formula bar", "false", true, "Finish the cell edit"], ["GridlinesCtrl+G", "true", false, ""]]);
    fireEvent.click(settings[1]!);
    expect(document.activeElement).toBe(returned);
  };
  try {
    fireEvent.click(host.trigger("View"));
    inspect();
    host.layout.resize(429);
    fireEvent.click(host.trigger("More menus"));
    const overflow = host.view.getByRole("menu", {name: "More menus"});
    expect(within(overflow).getAllByRole("menuitem").map(item => item.textContent)).toEqual(["View", "Insert", "Format", "Data"]);
    expand("app-menu-more-view");
    expect(host.view.getByRole("menu", {name: "View"}).id).not.toBe("app-menu-view");
    inspect();
    expect(actions).toEqual(["hide gridlines", "hide gridlines"]);
    expect(host.view.queryByRole("menu", {name: "More menus"})).toBeNull();
  } finally {host.dispose(); returned.remove();}
});

function pendingItems() {
  let resolve!: (items: AppMenuSourceItem[]) => void, reject!: (reason: Error) => void;
  const promise = new Promise<AppMenuSourceItem[]>((ready, fail) => {resolve = ready; reject = fail;});
  return {promise, resolve, reject};
}

it("preloads More > File > Open recent and shows only the current load's loading, ready or failure rows", async () => {
  const first = pendingItems(), stale = pendingItems(), failed = pendingItems();
  let load = first.promise;
  const host = mountBar(330, [{id: "file-save", label: "Save", enabled: true, run() {}}], new Map([["recent-workbooks", {
    load: () => load, iconId: "recent-workbook", enabled: true, emptyLabel: "No workbooks", failedLabel: "Workbooks unavailable",
  }]]));
  const more = () => fireEvent.click(host.trigger("More menus"));
  const recent = () => {
    fireEvent.click(host.view.getByTestId("app-menu-more-file"), {detail: 1});
    fireEvent.click(host.view.getByTestId("app-menu-submenu-file-open-recent"), {detail: 1});
    const menu = host.view.getByTestId("app-menu-submenu-file-open-recent-menu");
    return () => within(menu).getAllByRole<HTMLButtonElement>("menuitem").map(item => [item.textContent?.trim(), item.disabled]);
  };
  try {
    more();
    load = stale.promise;
    const firstRows = recent();
    expect(firstRows()).toEqual([["Loading…", true]]);
    await act(async () => {first.resolve([{key: "budget", label: "Budget", run() {}}]);});
    expect(firstRows()).toEqual([["Budget", false]]);
    more();
    more();
    expect(recent()()).toEqual([["Loading…", true]]);
    more();
    load = failed.promise;
    more();
    const failedRows = recent();
    expect(failedRows()).toEqual([["Loading…", true]]);
    await act(async () => {failed.reject(new Error("Unavailable"));});
    expect(failedRows()).toEqual([["Workbooks unavailable", true]]);
    await act(async () => {stale.resolve([{key: "scratch", label: "Old scratch", run() {}}]);});
    expect(failedRows()).toEqual([["Workbooks unavailable", true]]);
  } finally {host.dispose();}
});

it("clamps Data and right-aligns More inside the viewport", () => {
  vi.stubGlobal("innerWidth", 360);
  const host = mountBar(800);
  try {
    vi.spyOn(HTMLElement.prototype, "offsetWidth", "get").mockImplementation(function(this: HTMLElement) {
      return this.getAttribute("role") === "menu" ? 252 : 0;
    });
    const data = host.trigger("Data");
    fireEvent.click(data);
    expect(host.view.getByRole("menu", {name: "Data"}).style.left).toBe("100px");
    fireEvent.click(data);
    host.layout.resize(430);
    fireEvent.click(host.trigger("More menus"));
    expect(host.view.getByRole("menu", {name: "More menus"}).style.left).toBe("50px");
  } finally {host.dispose();}
});

function mockWorkspaceCanvas() {
  const canvas = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {
    get(target, key) {return Reflect.get(target, key) ?? (() => {});},
  });
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(canvas as unknown as CanvasRenderingContext2D);
}

it("opens one recent workbook through More, closes all three menus and returns focus to the grid", async () => {
  mockTitleLayout(330);
  mockWorkspaceCanvas();
  const opened: string[] = [];
  const library: WorkbookLibraryControls = {
    activeId: "current",
    list: async () => [{id: "budget", name: "Budget", fileName: null, source: null, size: null, createdAt: 0, updatedAt: 0, version: 1}],
    open: async id => {opened.push(id);},
    rename: async () => {}, duplicate: async () => {}, remove: async () => {}, download: async () => {},
    reloadSaved: async () => {}, saveAsNew: async () => {},
  };
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const controller = new WorkbookInteractionController(session, () => {});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}}
    library={library} persistenceState="saved" viewport={{width: 330, height: 400, scrollLeft: 0, scrollTop: 0}} />);
  try {
    fireEvent.click(view.getByTestId("app-menu-more"));
    fireEvent.click(view.getByTestId("app-menu-more-file"), {detail: 1});
    fireEvent.click(view.getByTestId("app-menu-submenu-file-open-recent"), {detail: 1});
    const recent = view.getByTestId("app-menu-submenu-file-open-recent-menu");
    const budget = await within(recent).findByRole("menuitem", {name: /^Budget/});
    expect(within(recent).getAllByRole("menuitem")).toEqual([budget]);
    expect(view.getAllByRole("menu")).toHaveLength(3);
    budget.focus();
    await act(async () => {fireEvent.click(budget);});
    expect(opened).toEqual(["budget"]);
    expect(view.queryAllByRole("menu")).toHaveLength(0);
    expect(document.activeElement).toBe(view.getByTestId("workbook-grid"));
  } finally {
    await act(async () => {view.unmount(); controller.dispose(); session.dispose();});
  }
});

it.each([
  {description: "More while Data stays collapsed", width: 430, prefix: ["File", "Edit", "View", "More menus"], left: "270px"},
  {description: "the restored Data trigger after widening with More open", width: 800, prefix: all, left: "300px"},
])("anchors Row outline to $description and still prefers a visible toolbar control", async ({width, prefix, left}) => {
  const layout = mockTitleLayout(430);
  mockWorkspaceCanvas();
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const controller = new WorkbookInteractionController(session, () => {});
  session.goTo("A2:J3");
  await session.execute({kind: "session.groupSelection", axis: "row", operation: "group"});
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={() => {}}
    persistenceState="saved" viewport={{width: 800, height: 400, scrollLeft: 0, scrollTop: 0}} />);
  try {
    expect(triggerList(view.getByRole("menubar"))).toEqual(["File", "Edit", "View", "More menus"]);
    const more = view.getByTestId("app-menu-more"), borders = view.getByTestId("workbook-toolbar-borders");
    for (const control of [more, borders]) {
      vi.spyOn(control, "getClientRects").mockReturnValue([control.getBoundingClientRect()] as unknown as DOMRectList);
    }
    fireEvent.click(more);
    fireEvent.click(view.getByTestId("app-menu-more-data"), {detail: 1});
    fireEvent.click(view.getByTestId("app-menu-submenu-data-group-outline"), {detail: 1});
    layout.resize(width);
    expect(triggerList(view.getByRole("menubar"))).toEqual(["File", "Edit", "View", "More menus"]);
    fireEvent.click(view.getByRole("menuitem", {name: "Row outline"}));
    const outline = await view.findByRole("dialog", {name: "Row outline"});
    expect(triggerList(view.getByRole("menubar"))).toEqual(prefix);
    await waitFor(() => expect([outline.style.left, outline.style.top]).toEqual([left, "36px"]));
    fireEvent.click(within(outline).getByRole("button", {name: "Close"}));
    await runFinderCommand(view.container, "border-style-options");
    const border = await view.findByRole("dialog", {name: "Border options"});
    await waitFor(() => expect([border.style.left, border.style.top]).toEqual(["150px", "70px"]));
    fireEvent.click(within(border).getByRole("button", {name: "Close"}));
    await waitFor(() => expect(document.activeElement).toBe(view.getByTestId("workbook-grid")));
  } finally {
    await act(async () => {view.unmount(); controller.dispose(); session.dispose();});
  }
});
