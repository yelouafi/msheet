// @vitest-environment jsdom
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import {contextSubmenu} from "./workbook-toolbar-test-helpers";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
import {expect, it, vi} from "vitest";
import {renderToStaticMarkup} from "react-dom/server";
import {createWorkbookSession, getWorkbookCommandCatalogReadModel} from "@msheet/session/runtime";
import {getWorkbookCommandFinderItems} from "../workbook-command-finder-items";
import {APP_MENU_DEFINITIONS} from "../app-menu-schema";
import {AppMenuIconSlot} from "../app-menu-icons";
import {WorkbookContextMenuIcon} from "../workbook-context-menu-icons";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";

it("lists Reapply immediately after Clear filter with shared refresh icons", () => {
  const data = APP_MENU_DEFINITIONS.find(menu => menu.category === "data")!;
  expect(data.items.slice(0, 3).map(node => node.kind === "command" ? node.commandId : null)).toEqual(["create-filter", "clear-filter", "reapply-filter"]);
  expect(renderToStaticMarkup(<AppMenuIconSlot iconId="reapply-filter" />)).toContain("tabler-icon-refresh");
  expect(renderToStaticMarkup(<WorkbookContextMenuIcon id="reapplyFilter" />)).toContain("tabler-icon-refresh");
});
it.each(["en", "fr"] as const)("localizes Reapply label keywords and all disabled messages (%s)", async language => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {}), sheetId = "sheet-1";
  const read = () => {
    const items = getWorkbookCommandFinderItems(getWorkbookCommandCatalogReadModel(session.snapshot()).items, language).filter(item => item.id === "reapply-filter");
    expect(items).toHaveLength(1); return items[0];
  };
  try {
    expect(read()).toMatchObject({enabled: false, label: language === "en" ? "Reapply filter" : "Réappliquer le filtre",
      disabledReason: language === "en" ? "Select a cell in a filtered range or table." : "Sélectionnez une cellule d’une plage ou d’un tableau filtré."});
    expect(read().keywords).toContain("reapply refresh rerun filter criteria");
    expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId},
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {}})).status).toBe("committed");
    expect(read().disabledReason).toBe(language === "en" ? "The filter has no criteria to reapply." : "Le filtre n’a aucun critère à réappliquer.");
    expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId}, criteria: {0: {type: "equals", value: "A"}}})).status).toBe("committed");
    expect(read().enabled).toBe(true); expect(read().disabledReason).toBeUndefined();
    session.beginEdit("draft");
    expect(read().disabledReason).toBe(language === "en" ? "Finish editing the cell first." : "Terminez d’abord la modification de la cellule.");
    session.cancelEdit();
    expect((await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...defaults, autoFilter: false}}})).status).toBe("committed");
    expect(read().disabledReason).toBe(language === "en" ? "Unprotect the sheet to change filters." : "Ôtez la protection de la feuille pour modifier les filtres.");
  } finally {session.dispose();}
});

it.each(["en", "fr"] as const)("grid context menu localizes and invokes Reapply (%s), and Data renders RefreshIcon", async language => {
  mockGridLayout();
  const session = createWorkbookSession({rows: 10, cols: 5}, error => {throw error;}), sheetId = "sheet-1";
  const controller = new WorkbookInteractionController(session, error => {throw error;});
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Kind"}, {row: 1, col: 0, input: "A"}, {row: 2, col: 0, input: "B"},
    ]})).status).toBe("committed");
    expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId},
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {0: {type: "equals", value: "A"}}})).status).toBe("committed");
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "B"}]})).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2: true});
    const view = render(<WorkbookWorkspace session={session} controller={controller} displayLanguage={language} onError={error => {throw error;}}
      viewport={{width: 800, height: 400, scrollLeft: 0, scrollTop: 0}} />);
    const label = language === "en" ? "Reapply filter" : "Réappliquer le filtre";
    fireEvent.click(view.getByRole("menuitem", {name: language === "en" ? "Data" : "Données"}));
    const dataItem = view.getByRole("menuitem", {name: label});
    expect(dataItem.querySelectorAll(".tabler-icon-refresh")).toHaveLength(1);
    fireEvent.click(view.getByRole("menuitem", {name: language === "en" ? "Data" : "Données"}));
    fireEvent.contextMenu(view.getByTestId("workbook-grid"), {clientX: 60, clientY: 34});
    const menu = await view.findByRole("menu", {name: language === "en" ? "Cell actions" : "Actions de cellule"});
    const item = within(contextSubmenu(menu, language === "en" ? "Filter" : "Filtrer")).getByRole("menuitem", {name: label});
    expect(item.getAttribute("data-testid")).toBe("workbook-context-reapplyFilter");
    expect((item as HTMLButtonElement).disabled).toBe(false);
    await act(async () => {fireEvent.click(item);});
    await waitFor(() => expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({1: true, 2: true}));
    expect(view.queryByTestId("workbook-context-menu")).toBeNull();
    expect(session.snapshot().history).toEqual({undoDepth: 4, redoDepth: 0});
  } finally {cleanup(); controller.dispose(); session.dispose(); vi.restoreAllMocks(); localStorage.clear();}
});
