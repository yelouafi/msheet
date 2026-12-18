// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, within} from "@testing-library/react";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {APP_MENU_DEFINITIONS, appMenuLabel, type AppMenuNode} from "../app-menu-schema";
vi.mock("../../store/spreadsheet-store", () => {throw new Error("Menu labels must not load the legacy store.");});
afterEach(() => {cleanup(); vi.restoreAllMocks(); localStorage.clear();});

/** Every menu-bar command that needs more input before anything happens (a dialog, a file picker, a card, a view, a panel that creates nothing until edited). */
const SURFACE_COMMANDS = [
  "file-workbooks", "file-open-workbook", "file-save-as", "file-version-history", "file-import-delimited", "print", "settings",
  "paste-special", "delete-cells", "find", "replace", "go-to", "fill-series",
  "insert-cells", "insert-hyperlink", "create-table", "insert-pivot-table", "pivot-field-list",
  "workbook-color-themes", "conditional-formatting",
  "protect-sheet", "unprotect-sheet", "cell-locking",
  "table-options", "named-range-manager", "data-validation", "text-to-columns", "remove-duplicates",
];
const emptyLibrary = {activeId: "active", list: async () => [], open: async () => {}, rename: async () => {}, duplicate: async () => {},
  remove: async () => {}, download: async () => {}, reloadSaved: async () => {}, saveAsNew: async () => {}};
/** Words that keep their capitals inside a sentence-case label. */
const PROPER = new Set(["PivotTable", "CSV/TSV", "CSV", "TSV", "XLSX", "Excel"]);

async function mount(displayLanguage: "en" | "fr") {
  const context = new Proxy({measureText: (text: string) => ({width: text.length * 8})}, {get(target, key) {return Reflect.get(target, key) ?? (() => {});}});
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue(context as unknown as CanvasRenderingContext2D);
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(session, () => {});
  await session.pasteText("10\n20");
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage={displayLanguage} onError={() => {}}
    onNewWorkbook={() => {}} onOpenFile={async () => {}} onDisplayLanguageChange={() => {}} onSave={async () => true}
    onSaveCopy={async () => {}} onDownloadXlsx={async () => {}} onMakeCopy={async () => {}} library={emptyLibrary}
    viewport={{width: 800, height: 400, scrollLeft: 0, scrollTop: 0}} />);
  return {session, view, dispose() {view.unmount(); controller.dispose(); session.dispose();}};
}

/** The visible label of every command in every menu-bar menu and submenu, by command id (category-qualified). */
function readMenuLabels(view: ReturnType<typeof render>) {
  const labels = new Map<string, string>();
  const bar = view.getByRole("menubar");
  const collect = (menu: HTMLElement, category: string) => {
    for (const item of Array.from(menu.querySelectorAll<HTMLElement>(":scope > [data-command-id], :scope > [role=group] > [data-command-id]"))) {
      const label = item.querySelector(":scope > span.flex-1")!.textContent!;
      labels.set(`${category}:${item.dataset.commandId}`, label);
    }
    for (const trigger of Array.from(menu.querySelectorAll<HTMLElement>(":scope > [data-testid^=app-menu-submenu-]")).filter(node => !node.dataset.testid!.endsWith("-menu"))) {
      fireEvent.click(trigger, {detail: 1});
      collect(view.getByTestId(`${trigger.dataset.testid}-menu`), category);
    }
  };
  for (const definition of APP_MENU_DEFINITIONS) {
    const trigger = bar.querySelector<HTMLElement>(`[aria-controls="app-menu-${definition.category}"]`)!;
    fireEvent.click(trigger);
    collect(view.container.querySelector<HTMLElement>(`#app-menu-${definition.category}`)!, definition.category);
    fireEvent.click(trigger);
  }
  return labels;
}

it("declares exactly the surface-opening commands in the menu schema", () => {
  const surfaces = new Set<string>();
  const walk = (nodes: readonly AppMenuNode[]) => {for (const node of nodes) {
    if (node.kind === "command" && node.opensSurface) surfaces.add(node.commandId);
    if (node.kind === "submenu") walk(node.items);
  }};
  for (const definition of APP_MENU_DEFINITIONS) walk(definition.items);
  expect([...surfaces].sort()).toEqual([...SURFACE_COMMANDS].sort());
  expect(appMenuLabel("Border options…", false)).toBe("Border options");
  expect(appMenuLabel("Fill series…", true)).toBe("Fill series…");
  expect(appMenuLabel("Settings", true)).toBe("Settings…");
});

it.each(["en", "fr"] as const)("ends a %s menu label with an ellipsis exactly when the command opens a surface", async language => {
  const host = await mount(language);
  try {
    const labels = readMenuLabels(host.view);
    expect(labels.size).toBe(151);
    const surfaces = [...labels].filter(([key]) => SURFACE_COMMANDS.includes(key.split(":")[1]!));
    expect(surfaces.map(([key]) => key).sort()).toEqual([
      "data:data-validation", "data:named-range-manager", "data:remove-duplicates",
      "data:table-options", "data:text-to-columns", "data:create-table",
      "edit:delete-cells", "edit:fill-series", "edit:find", "edit:go-to", "edit:paste-special", "edit:replace",
      "file:file-import-delimited", "file:file-open-workbook", "file:file-save-as", "file:file-workbooks", "file:print", "file:settings",
      "format:cell-locking", "format:conditional-formatting", "format:protect-sheet",
      "format:workbook-color-themes",
      "insert:create-table", "insert:insert-cells", "insert:insert-hyperlink", "insert:insert-pivot-table", "insert:pivot-field-list",
    ].sort());
    for (const [key, label] of labels) expect([key, label.endsWith("…")]).toEqual([key, SURFACE_COMMANDS.includes(key.split(":")[1]!)]);
    expect(labels.get("format:workbook-color-themes")).toBe(language === "en" ? "Workbook color themes…" : "Couleurs du thème du classeur…");
    expect(labels.get("data:reapply-filter")).toBe(language === "en" ? "Reapply filter" : "Réappliquer le filtre");
    expect(labels.get("edit:clear-content")).toBe(language === "en" ? "Clear content" : "Effacer le contenu");
  } finally {host.dispose();}
});

it("writes English menu labels in sentence case", async () => {
  const host = await mount("en");
  try {
    const labels = readMenuLabels(host.view);
    expect(labels.size).toBe(151);
    const titleCased = [...labels].filter(([, label]) => label.split(/\s+/).slice(1)
      .some(word => /^[A-Z][a-z]/.test(word) && !PROPER.has(word.replace(/[…,:]$/, ""))));
    expect(titleCased).toEqual([]);
    expect(labels.get("data:named-range-manager")).toBe("Named range manager…");
    expect(labels.get("data:text-to-columns")).toBe("Text to columns…");
    expect(labels.get("insert:create-table")).toBe("Table…");
    expect(labels.get("data:create-table")).toBe("Create table…");
    expect([labels.get("insert:insert-chart"), labels.get("insert:insert-pivot-table")]).toEqual(["Chart", "PivotTable…"]);
    expect([labels.get("format:border-style-options"), labels.get("data:outline-rows")]).toEqual(["Border options", "Row outline"]);
    expect(labels.get("file:file-new-workbook")).toBe("New workbook");
  } finally {host.dispose();}
});

it.each(["en", "fr"] as const)("labels %s command finder entries with the menu bar's ellipsis rule", async language => {
  const host = await mount(language);
  try {
    const grid = host.view.getByTestId("workbook-grid"); grid.focus(); fireEvent.keyDown(grid, {key: "/", altKey: true});
    const input = await host.view.findByTestId("command-finder-input");
    // Each command found by its id words (every finder entry's keywords include them).
    const label = (id: string) => {
      fireEvent.change(input, {target: {value: id.replaceAll("-", " ")}});
      return host.view.container.ownerDocument.querySelector(`[role=option][data-command-id="${id}"] .font-medium`)?.textContent;
    };
    // This workspace has no library: Workbooks… and Version history… are not offered.
    const present = SURFACE_COMMANDS.filter(id => id !== "unprotect-sheet" && id !== "file-workbooks" && id !== "file-version-history");
    expect(present).toHaveLength(25);
    for (const id of present) expect([id, label(id)?.endsWith("…")]).toEqual([id, true]);
    for (const id of ["insert-chart", "clear-content", "file-new-workbook", "border-style-options", "outline-rows", "trim-whitespace"])
      expect([id, label(id)?.endsWith("…")]).toEqual([id, false]);
    expect([label("settings"), label("create-table"), label("insert-chart")]).toEqual(language === "en"
      ? ["Settings…", "Create table…", "Insert chart"] : ["Paramètres…", "Créer un tableau…", "Insérer un graphique"]);
  } finally {host.dispose();}
});

it("shows French reasons for disabled Data commands, and none once the source is valid", async () => {
  const host = await mount("fr");
  try {
    const item = (id: string) => host.view.container.querySelector<HTMLButtonElement>(`[data-command-id="${id}"]`)!;
    const openData = () => fireEvent.click(host.view.getByRole("menuitem", {name: "Données"}));
    await act(async () => {host.session.goTo("A1:B2");});
    openData();
    expect([item("text-to-columns").disabled, item("text-to-columns").title]).toEqual([true, "La conversion du texte en colonnes nécessite une sélection dans une seule colonne."]);
    openData();
    await act(async () => {host.session.goTo("A1:A2");});
    openData();
    expect([item("text-to-columns").disabled, item("text-to-columns").title]).toEqual([false, ""]);
    openData();
    await act(async () => {host.session.goTo("D5");});
    openData();
    expect([item("create-filter").disabled, item("create-filter").title]).toEqual([true, "Sélectionnez une plage avec une ligne d’en-tête et des données."]);
    openData();
    fireEvent.click(host.view.getByRole("menuitem", {name: "Édition"}));
    expect([item("duplicate-object").disabled, item("duplicate-object").title]).toEqual([true, "Sélectionnez d’abord un graphique, une image ou un segment."]);
  } finally {host.dispose();}
});

it("shows why Paste Special is unavailable on its menu items, and no reason once something is copied", async () => {
  const host = await mount("en");
  try {
    const open = () => {
      fireEvent.click(host.view.getByRole("menuitem", {name: "Edit"}));
      fireEvent.click(host.view.getByTestId("app-menu-submenu-edit-paste-special"), {detail: 1});
      return within(host.view.getByTestId("app-menu-submenu-edit-paste-special-menu"));
    };
    let menu = open();
    const values = menu.getByRole("menuitem", {name: "Values"}) as HTMLButtonElement;
    expect([values.disabled, values.title]).toEqual([true, "Copy cells in this workbook first."]);
    const dialog = menu.getByRole("menuitem", {name: "More paste options…"}) as HTMLButtonElement;
    expect([dialog.disabled, dialog.title]).toEqual([true, "Copy cells in this workbook first."]);
    fireEvent.click(host.view.getByRole("menuitem", {name: "Edit"}));
    await act(async () => {host.session.copySelection();});
    menu = open();
    const enabled = menu.getByRole("menuitem", {name: "Values"}) as HTMLButtonElement;
    expect([enabled.disabled, enabled.title]).toEqual([false, ""]);
  } finally {host.dispose();}
});
