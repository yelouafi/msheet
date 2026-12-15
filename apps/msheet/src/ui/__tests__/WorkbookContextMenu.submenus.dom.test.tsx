// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {afterEach, expect, it, vi} from "vitest";
import {createWorkbookSession, type WorkbookContextMenuReadModel, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {WorkbookContextMenu} from "../WorkbookContextMenu";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";

const sheetId = "sheet-1";
afterEach(() => {cleanup(); vi.restoreAllMocks(); localStorage.clear();});

async function mount(setup: (session: WorkbookSession) => Promise<void> = async () => {}, displayLanguage: "en" | "fr" = "en") {
  mockGridLayout();
  vi.spyOn(navigator, "platform", "get").mockReturnValue("MacIntel");
  const session = createWorkbookSession({rows: 20, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  const controller = new WorkbookInteractionController(session, error => {throw error;});
  await setup(session);
  const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage={displayLanguage} onError={error => {throw error;}}
    viewport={{width: 800, height: 400, scrollLeft: 0, scrollTop: 0}} />);
  const grid = view.getByTestId("workbook-grid");
  /** Right-clicks a point of the grid (A1 by default) and returns the open root menu. */
  const open = async (point = {clientX: 60, clientY: 34}) => {
    fireEvent.contextMenu(grid, point);
    return within(document.body).findByTestId("workbook-context-menu");
  };
  return {session, view, grid, open, dispose: () => {cleanup(); controller.dispose(); session.dispose();}};
}
const cell = (session: WorkbookSession, row: number, col: number) => session.snapshot().workbook.cell(sheetId, {row, col})?.input;
const filled = async (session: WorkbookSession) => {await session.pasteText("a\tb\nc\td");};
const firstEnabled = (menu: HTMLElement) => within(menu).getAllByRole("menuitem").find(item => !(item as HTMLButtonElement).disabled);
const submenu = (id: string) => within(document.body).queryByTestId(`workbook-context-${id}-menu`);
const opener = (menu: HTMLElement, id: string) => {
  const trigger = within(menu).getByTestId(`workbook-context-${id}-trigger`) as HTMLButtonElement;
  fireEvent.click(trigger, {detail: 1});
  const nested = submenu(id); if (!nested) throw new Error(`Expected the ${id} submenu`);
  return within(nested);
};

it.each([["insert", "Insert"], ["delete", "Delete"], ["clear", "Clear"], ["filter", "Filter"], ["fill", "Fill"], ["dataTools", "Data tools"]] as const)(
  "opens the cell menu's %s submenu by hover, click and keyboard and closes only it", async (id, label) => {
    const f = await mount(filled);
    try {
      const menu = await f.open();
      const trigger = within(menu).getByTestId(`workbook-context-${id}-trigger`) as HTMLButtonElement;
      expect([trigger.disabled, trigger.getAttribute("aria-haspopup"), trigger.textContent]).toEqual([false, "menu", label]);
      expect(submenu(id)).toBeNull();
      fireEvent.mouseEnter(trigger);
      expect(submenu(id)?.getAttribute("aria-label")).toBe(label);
      fireEvent.keyDown(within(submenu(id)!).getAllByRole("menuitem")[0], {key: "Escape"});
      expect(submenu(id)).toBeNull();
      fireEvent.click(trigger, {detail: 1});
      expect(submenu(id)).not.toBeNull();
      fireEvent.keyDown(within(submenu(id)!).getAllByRole("menuitem")[0], {key: "ArrowLeft"});
      expect(submenu(id)).toBeNull();
      for (const [key, close] of [["ArrowRight", "ArrowLeft"], ["Enter", "Escape"]] as const) {
        trigger.focus(); fireEvent.keyDown(trigger, {key});
        const nested = submenu(id)!;
        await waitFor(() => expect(document.activeElement).toBe(firstEnabled(nested)));
        fireEvent.keyDown(document.activeElement!, {key: close});
        expect(submenu(id)).toBeNull();
        expect(document.activeElement).toBe(trigger);
        expect(within(document.body).getByTestId("workbook-context-menu")).toBe(menu);
      }
      fireEvent.keyDown(trigger, {key: "Escape"});
      expect(within(document.body).queryByTestId("workbook-context-menu")).toBeNull();
    } finally {f.dispose();}
  });

it("runs items inside the Insert, Fill and Data tools submenus", async () => {
  const f = await mount(async session => {await session.pasteText("5\n\n  tea  "); session.goTo("A1");});
  try {
    fireEvent.click(opener(await f.open(), "insert").getByTestId("workbook-context-row.insertBefore"));
    await waitFor(() => expect(cell(f.session, 1, 0)).toBe("5"));
    expect(cell(f.session, 0, 0)).toBeUndefined();
    act(() => {f.session.goTo("A2:A3");});
    fireEvent.click(opener(await f.open({clientX: 60, clientY: 58}), "fill").getByTestId("workbook-context-fill.down"));
    await waitFor(() => expect(cell(f.session, 2, 0)).toBe("5"));
    act(() => {f.session.goTo("A4");});
    fireEvent.click(opener(await f.open({clientX: 60, clientY: 106}), "dataTools").getByTestId("workbook-context-trimWhitespace"));
    await waitFor(() => expect(f.session.snapshot().workbook.cell(sheetId, {row: 3, col: 0})?.value).toBe("tea"));
    fireEvent.click(opener(await f.open({clientX: 60, clientY: 106}), "dataTools").getByTestId("workbook-context-removeDuplicates"));
    expect((await f.view.findByRole("dialog", {name: "Remove duplicates"})).getAttribute("role")).toBe("dialog");
    expect(within(document.body).queryByTestId("workbook-context-menu")).toBeNull();
  } finally {f.dispose();}
});

it("disables a cell submenu whose items are all unavailable, without a reason when an item states none", async () => {
  const f = await mount(async session => {
    await session.pasteText("Kind\nA\nB"); session.goTo("A2");
    await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  });
  try {
    const menu = await f.open({clientX: 60, clientY: 58});
    // Every fill direction states the single-cell reason, so it labels the whole submenu.
    const fill = within(menu).getByTestId("workbook-context-fill-trigger") as HTMLButtonElement;
    expect([fill.disabled, fill.title]).toEqual([true, "Select the cells to fill, including the source cell."]);
    fireEvent.click(fill, {detail: 1}); fireEvent.mouseEnter(fill); fireEvent.keyDown(fill, {key: "ArrowRight"});
    expect(submenu("fill")).toBeNull();
    // Filter by cell value states no reason, so the protected Create filter reason does not label the whole submenu.
    const filter = within(menu).getByTestId("workbook-context-filter-trigger") as HTMLButtonElement;
    expect([filter.disabled, filter.title]).toEqual([true, ""]);
    expect((within(menu).getByTestId("workbook-context-insert-trigger") as HTMLButtonElement).disabled).toBe(false);
  } finally {f.dispose();}
});

it.each([
  ["en", "Filter", "Select one range to filter.", "The filter has no criteria to reapply."],
  ["fr", "Filtrer", "Sélectionnez une seule plage à filtrer.", "Le filtre n’a aucun critère à réappliquer."],
] as const)("shows filter reasons on disabled Create and Reapply filter items (%s)", async (language, label, multipleRanges, noCriteria) => {
  const f = await mount(async session => {
    await session.pasteText("Kind\nA\nB");
    session.select(sheetId, {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}, {start: {row: 5, col: 3}, end: {row: 5, col: 3}}]});
  }, language);
  try {
    const items = opener(await f.open({clientX: 60, clientY: 58}), "filter");
    expect(within(document.body).getByTestId("workbook-context-filter-menu").getAttribute("aria-label")).toBe(label);
    expect((items.getByTestId("workbook-context-filterByCellValue") as HTMLButtonElement).disabled).toBe(false);
    const create = items.getByTestId("workbook-context-createFilter") as HTMLButtonElement;
    expect([create.disabled, create.title]).toEqual([true, multipleRanges]);
    fireEvent.keyDown(create, {key: "Escape"}); fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    await act(async () => {
      expect((await f.session.execute({kind: "filter.set", target: {kind: "range", sheetId, filterId: "default"},
        range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {}})).status).toBe("committed");
      f.session.goTo("A2");
    });
    const filtered = opener(await f.open({clientX: 60, clientY: 58}), "filter");
    const reapply = filtered.getByTestId("workbook-context-reapplyFilter") as HTMLButtonElement;
    expect([reapply.disabled, reapply.title]).toEqual([true, noCriteria]);
    expect((filtered.getByTestId("workbook-context-clearFilter") as HTMLButtonElement).title).toBe("");
  } finally {f.dispose();}
});

it.each([
  ["en", "Select the cells to fill, including the source cell.", "Select at least two rows to fill up or down.", "Select at least two columns to fill left or right."],
  ["fr", "Sélectionnez les cellules à recopier, y compris la cellule source.", "Sélectionnez au moins deux lignes pour recopier vers le haut ou le bas.",
    "Sélectionnez au moins deux colonnes pour recopier vers la gauche ou la droite."],
] as const)("explains unavailable Fill directions on the trigger and items (%s)", async (language, singleCell, singleRow, singleColumn) => {
  const f = await mount(filled, language);
  try {
    act(() => {f.session.goTo("A1");});
    const fill = within(await f.open()).getByTestId("workbook-context-fill-trigger") as HTMLButtonElement;
    expect([fill.disabled, fill.title]).toEqual([true, singleCell]);
    fireEvent.keyDown(fill, {key: "Escape"});
    const titles = (items: ReturnType<typeof opener>) => ["down", "up", "left", "right"].map(direction => {
      const item = items.getByTestId(`workbook-context-fill.${direction}`) as HTMLButtonElement;
      return [item.disabled, item.title];
    });
    act(() => {f.session.goTo("A1:C1");});
    expect(titles(opener(await f.open(), "fill"))).toEqual([[true, singleRow], [true, singleRow], [false, ""], [false, ""]]);
    fireEvent.keyDown(document.activeElement!, {key: "Escape"}); fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    act(() => {f.session.goTo("A1:A3");});
    expect(titles(opener(await f.open(), "fill"))).toEqual([[false, ""], [false, ""], [true, singleColumn], [true, singleColumn]]);
  } finally {f.dispose();}
});

it("keeps shortcut hints on Clear content and Fill down/right inside their submenus", async () => {
  const f = await mount(filled);
  try {
    const menu = await f.open();
    const hint = (item: HTMLElement) => item.querySelector("kbd")?.textContent;
    expect(hint(opener(menu, "clear").getByTestId("workbook-context-clear.content"))).toBe("Delete");
    const fill = opener(menu, "fill");
    expect(["down", "up", "left", "right"].map(direction => hint(fill.getByTestId(`workbook-context-fill.${direction}`)))).toEqual(["⌘D", undefined, undefined, "⌘R"]);
  } finally {f.dispose();}
});

it.each([["row", {clientX: 20, clientY: 58}], ["column", {clientX: 160, clientY: 10}], ["all", {clientX: 20, clientY: 10}]] as const)(
  "keeps Clear and structure items flat in the %s menu", async (kind, point) => {
    const f = await mount(filled);
    try {
      const menu = await f.open(point);
      expect(menu.getAttribute("aria-label")).toBe(kind === "row" ? "Row actions" : kind === "column" ? "Column actions" : "Cell actions");
      expect(["clear.content", "clear.formatting", "clear.all"].map(id => within(menu).getByTestId(`workbook-context-${id}`).textContent))
        .toEqual(["Clear contentDelete", "Clear formatting", "Clear all"]);
      expect(["insert", "delete", "clear", "filter", "fill", "dataTools"].filter(id => within(menu).queryByTestId(`workbook-context-${id}-trigger`))).toEqual([]);
    } finally {f.dispose();}
  });

it("labels a disabled submenu only when all its items share one reason, and rejects an unmapped reason", () => {
  const frame = {frame: {renderTransaction: {viewport: {width: 800, height: 600}}}} as unknown as Parameters<typeof WorkbookContextMenu>[0]["frame"];
  const model = (items: WorkbookContextMenuReadModel["sections"][number]["items"]) =>
    ({kind: "cell", sheetId, revision: 1, sections: [{id: "filter", items}]}) as unknown as WorkbookContextMenuReadModel;
  const show = (items: WorkbookContextMenuReadModel["sections"][number]["items"]) => render(<WorkbookContextMenu frame={frame} anchor={{x: 0, y: 0}}
    model={model(items)} run={async () => {}} close={() => {}} />);
  let view = show([{id: "clearFilter", enabled: false, disabledReason: "protected", command: null},
    {id: "reapplyFilter", enabled: false, disabledReason: "protected", command: null}]);
  expect((view.getByTestId("workbook-context-filter-trigger") as HTMLButtonElement).title).toBe("Unprotect the sheet to change filters.");
  view.unmount();
  view = show([{id: "clearFilter", enabled: false, disabledReason: "protected", command: null},
    {id: "reapplyFilter", enabled: false, disabledReason: "noCriteria", command: null}]);
  expect((view.getByTestId("workbook-context-filter-trigger") as HTMLButtonElement).title).toBe("");
  view.unmount();
  vi.spyOn(console, "error").mockImplementation(() => {});
  expect(() => show([{id: "filterByCellValue", enabled: false, disabledReason: "protected", command: null}]))
    .toThrow("Missing disabled-reason messages for context menu item filterByCellValue");
});

const rootItems = (menu: HTMLElement) => Array.from(menu.querySelectorAll('[role="menuitem"]'), item => item.getAttribute("data-testid")!.replace(/^workbook-context-/, ""));
const cellRoot = ["pasteSpecial-trigger", "insert-trigger", "delete-trigger", "clear-trigger", "filter-trigger", "fill-trigger", "dataTools-trigger", "note.add", "hyperlink.insert"];
it("renders the cell menu's root items in the session order, with clipboard insert items flat", async () => {
  const f = await mount(filled);
  try {
    expect(rootItems(await f.open())).toEqual(["cut", "copy", "paste", ...cellRoot]);
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    act(() => {f.session.goTo("A1"); f.session.cutSelection();});
    expect(rootItems(await f.open({clientX: 60 + 4 * 100, clientY: 34 + 4 * 24}))).toEqual(["cut", "copy", "paste", "insertCut.down", "insertCut.right", ...cellRoot]);
    fireEvent.keyDown(document.activeElement!, {key: "Escape"});
    act(() => {f.session.goTo("A1"); f.session.copySelection();});
    expect(rootItems(await f.open({clientX: 60 + 4 * 100, clientY: 34 + 4 * 24}))).toEqual(["cut", "copy", "paste", "insertCopied.down", "insertCopied.right", ...cellRoot]);
  } finally {f.dispose();}
});

it.each([
  ["en", ["Insert", "Delete", "Clear", "Filter", "Fill", "Data tools"]],
  ["fr", ["Insérer", "Supprimer", "Effacer", "Filtrer", "Recopier", "Outils de données"]],
] as const)("labels the cell submenu triggers and their menus (%s)", async (language, labels) => {
  const f = await mount(filled, language);
  try {
    const menu = await f.open(), ids = ["insert", "delete", "clear", "filter", "fill", "dataTools"];
    expect(ids.map(id => within(menu).getByTestId(`workbook-context-${id}-trigger`).textContent)).toEqual([...labels]);
    expect(ids.map(id => {fireEvent.click(within(menu).getByTestId(`workbook-context-${id}-trigger`), {detail: 1}); return submenu(id)?.getAttribute("aria-label");}))
      .toEqual([...labels]);
  } finally {f.dispose();}
});

it.each([["en", "Unprotect the sheet to change filters."], ["fr", "Ôtez la protection de la feuille pour modifier les filtres."]] as const)(
  "explains a disabled Clear filter on a sheet protected with AutoFilter allowed (%s)", async (language, reason) => {
    const f = await mount(async session => {
      await session.pasteText("Kind\nA\nB"); session.goTo("A2");
      expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId, filterId: "default"},
        range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {0: {type: "equals", value: "A"}}})).status).toBe("committed");
      expect((await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, autoFilter: true}}})).status).toBe("committed");
    }, language);
    try {
      const items = opener(await f.open({clientX: 60, clientY: 58}), "filter");
      const clearFilter = items.getByTestId("workbook-context-clearFilter") as HTMLButtonElement;
      expect([clearFilter.disabled, clearFilter.title]).toEqual([true, reason]);
      expect((items.getByTestId("workbook-context-reapplyFilter") as HTMLButtonElement).disabled).toBe(false);
    } finally {f.dispose();}
  });

it("keeps keyboard focus in the menu after a submenu command is rejected, then Escape closes it", async () => {
  const f = await mount(async session => {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=SEQUENCE(2,1)"}]})).status).toBe("committed");
    session.goTo("A2"); await session.clearHistory();
  });
  const user = userEvent.setup();
  try {
    const before = f.session.snapshot();
    expect(before.workbook.cell(sheetId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 2});
    const menu = await f.open({clientX: 60, clientY: 58});
    const trigger = within(menu).getByTestId("workbook-context-clear-trigger");
    trigger.focus(); fireEvent.keyDown(trigger, {key: "ArrowRight"});
    const item = within(submenu("clear")!).getByTestId("workbook-context-clear.content");
    await waitFor(() => expect(document.activeElement).toBe(item));
    await user.keyboard("{Enter}");
    await within(menu).findByRole("alert");
    await waitFor(() => expect(document.activeElement).toBe(within(submenu("clear")!).getByTestId("workbook-context-clear.content")));
    expect(f.session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(f.session.snapshot().history).toEqual(before.history);
    await user.keyboard("{Escape}");
    expect(submenu("clear")).toBeNull();
    expect(document.activeElement).toBe(trigger);
    await user.keyboard("{Escape}");
    expect(within(document.body).queryByTestId("workbook-context-menu")).toBeNull();
    await waitFor(() => expect(document.activeElement).toBe(f.grid));
  } finally {f.dispose();}
});
