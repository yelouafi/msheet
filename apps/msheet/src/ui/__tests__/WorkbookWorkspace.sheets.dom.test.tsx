// @vitest-environment jsdom
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {act, cleanup, fireEvent, render, waitFor, within} from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import {createWorkbookSession, type WorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {WorkbookWorkspace} from "../WorkbookWorkspace";
import {mockGridLayout} from "./grid-canvas-dom-test-harness";
vi.mock("../../store/spreadsheet-store", () => {throw Error("Current sheet tests must not load the legacy store.");});
describe("current workspace worksheet tabs", () => {
  let session: WorkbookSession, controller: WorkbookInteractionController;
  const onError = vi.fn();
  beforeEach(() => {mockGridLayout(); session = createWorkbookSession({rows: 20, cols: 10}, onError); controller = new WorkbookInteractionController(session, onError);});
  afterEach(() => {cleanup(); controller.dispose(); session.dispose(); expect(onError).not.toHaveBeenCalled(); onError.mockClear(); vi.restoreAllMocks(); localStorage.clear();});
  const mount = () => render(<WorkbookWorkspace session={session} controller={controller} displayLanguage="en" onError={onError} viewport={{width: 1200, height: 800, scrollLeft: 0, scrollTop: 0}} />);
  it("announces sheet actions and exposes tab navigation affordances", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const tabList = within(container).getByRole("tablist", { name: "Worksheets" });
    expect(tabList.getAttribute("aria-describedby")).toBe("sheet-tabs-keyboard-hint");
    expect(within(container).getByRole("button", { name: "Scroll sheet tabs left" })).toBeTruthy();
    expect(within(container).getByRole("button", { name: "Scroll sheet tabs right" })).toBeTruthy();

    await user.click(within(container).getByRole("button", {name: "Add sheet"}));
    expect(await within(document.body).findByText("Worksheet added")).toBeTruthy();

    const tabs = within(container).getAllByRole("tab");
    const activeTab = tabs[tabs.length - 1]!;
    fireEvent.contextMenu(activeTab, { clientX: 120, clientY: 300 });
    const menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    expect(within(menu).getByText("F2")).toBeTruthy();
    expect(within(menu).getByRole("menuitem", { name: /Delete sheet/ }).className)
      .toContain("text-red-700");
  });

  it("opens and operates the sheet menu from the keyboard", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    await user.click(within(container).getByRole("button", {name: "Add sheet"}));

    const tabs = within(container).getAllByRole("tab");
    tabs[1]!.focus();
    fireEvent.keyDown(tabs[1]!, { key: "F10", shiftKey: true });
    const menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    const firstItem = within(menu).getByRole("menuitem", { name: "Move or copy…" });
    await waitFor(() => expect(document.activeElement).toBe(firstItem));

    await user.keyboard("{End}");
    const deleteItem = within(menu).getByRole("menuitem", { name: "Delete sheet" });
    expect(document.activeElement).toBe(deleteItem);
    await user.keyboard("{ArrowUp}");
    expect(document.activeElement).toBe(
      within(menu).getByRole("menuitem", { name: "Hide sheet" }),
    );
    await user.keyboard("{Enter}");

    await waitFor(() => {
      expect(within(container).getAllByRole("tab")).toHaveLength(1);
      expect(within(container).getByRole("tab", { name: /Sheet1/ }))
        .toBe(document.activeElement);
    });
  });

  it("uses an accessible sheet menu and confirms destructive deletion", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await user.click(within(container).getByRole("button", {name: "Add sheet"}));
    const tabs = within(container).getAllByRole("tab");
    expect(tabs).toHaveLength(2);
    expect(tabs[1]?.getAttribute("aria-selected")).toBe("true");

    const before = session.snapshot();
    fireEvent.contextMenu(tabs[1], { clientX: 160, clientY: 300 });
    const menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Delete sheet" }));

    let dialog = within(document.body).getByRole("dialog", { name: "Delete worksheet?" });
    expect(dialog.textContent).toContain("Sheet2");
    expect(within(container).getAllByRole("tab")).toHaveLength(2);

    let cancelButton = within(dialog).getByRole("button", { name: "Cancel" });
    let deleteButton = within(dialog).getByRole("button", { name: "Delete sheet" });
    await waitFor(() => expect(document.activeElement).toBe(cancelButton));
    deleteButton.focus();
    await user.tab();
    expect(document.activeElement).toBe(cancelButton);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(deleteButton);

    await user.click(cancelButton);
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    fireEvent.contextMenu(tabs[1], {clientX: 160, clientY: 300});
    await user.click(within(within(document.body).getByRole("menu", {name: "Sheet actions"})).getByRole("menuitem", {name: "Delete sheet"}));
    dialog = within(document.body).getByRole("dialog", {name: "Delete worksheet?"});
    deleteButton = within(dialog).getByRole("button", {name: "Delete sheet"});
    await user.click(deleteButton);
    await waitFor(() => {
      expect(within(container).getAllByRole("tab")).toHaveLength(1);
    });
    const after = session.snapshot();
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().activeSheetId).toBe(before.activeSheetId);
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  });

  it("hides worksheets and restores them through the accessible Unhide dialog", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await user.click(within(container).getByRole("button", {name: "Add sheet"}));
    let tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet1", "Sheet2"]);

    const before = session.snapshot();
    fireEvent.contextMenu(tabs[1], { clientX: 160, clientY: 300 });
    let menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Hide sheet" }));

    await waitFor(() => {
      expect(within(container).getAllByRole("tab")).toHaveLength(1);
    });
    const hidden = session.snapshot();
    tabs = within(container).getAllByRole("tab");
    expect(tabs[0]?.textContent).toBe("Sheet1");
    expect(tabs[0]?.getAttribute("aria-selected")).toBe("true");
    expect(await within(document.body).findByText("Hidden Sheet2")).toBeTruthy();

    fireEvent.contextMenu(tabs[0], { clientX: 120, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    expect(within(menu).getByRole("menuitem", { name: "Hide sheet" })
      .hasAttribute("disabled")).toBe(true);
    await user.click(within(menu).getByRole("menuitem", { name: "Unhide sheet…" }));

    const dialog = within(document.body).getByRole("dialog", { name: "Unhide worksheet" });
    const select = within(dialog).getByTestId("unhide-sheet-select");
    expect(document.activeElement).toBe(select);
    expect((select as HTMLSelectElement).value).toBe(session.snapshot().workbook.sheets[1].id);
    const unhideButton = within(dialog).getByRole("button", { name: "Unhide" });
    unhideButton.focus();
    await user.tab();
    expect(document.activeElement).toBe(select);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(unhideButton);
    await user.click(within(dialog).getByRole("button", { name: "Unhide" }));

    await waitFor(() => {
      expect(within(container).getAllByRole("tab")).toHaveLength(2);
    });
    expect(within(container).getAllByRole("tab").map((tab) => tab.textContent))
      .toEqual(["Sheet1", "Sheet2"]);
    expect(await within(document.body).findByText("Unhidden Sheet2")).toBeTruthy();
    const restored = session.snapshot();
    expect(restored.history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(hidden.workbook.document());
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo(); await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(restored.workbook.document());
  });

  it("sets and clears durable sheet tab colors through an accessible palette", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    const sheetId = session.snapshot().activeSheetId;
    const before = session.snapshot();
    let tab = within(container).getByRole("tab", { name: /Sheet1/ });

    fireEvent.contextMenu(tab, { clientX: 120, clientY: 300 });
    let menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Tab color…" }));

    let dialog = within(document.body).getByRole("dialog", {
      name: "Worksheet tab color",
    });
    const noColor = within(dialog).getByRole("radio", { name: "No tab color" });
    await waitFor(() => expect(document.activeElement).toBe(noColor));
    expect(noColor.getAttribute("aria-checked")).toBe("true");
    expect(within(dialog).getByTestId("sheet-tab-color-custom")).toBeTruthy();
    const radios = within(dialog).getAllByRole("radio");
    expect(radios.filter((radio) => (radio as HTMLElement).tabIndex === 0))
      .toEqual([noColor]);

    await user.keyboard("{ArrowRight}");
    const firstSwatch = within(dialog).getAllByTestId("sheet-tab-color-swatch")[0]!;
    expect(firstSwatch.getAttribute("data-color")).toBe("#ffffff");
    expect(document.activeElement).toBe(firstSwatch);
    expect(firstSwatch.getAttribute("aria-checked")).toBe("true");
    expect(radios.filter((radio) => (radio as HTMLElement).tabIndex === 0))
      .toEqual([firstSwatch]);

    await user.keyboard("{End}");
    const swatches = within(dialog).getAllByTestId("sheet-tab-color-swatch");
    const lastSwatch = swatches[swatches.length - 1]!;
    expect(document.activeElement).toBe(lastSwatch);
    expect(lastSwatch.getAttribute("aria-checked")).toBe("true");
    await user.keyboard("{Home}");
    expect(document.activeElement).toBe(noColor);
    await user.keyboard("{ArrowLeft}");
    expect(document.activeElement).toBe(lastSwatch);
    await user.keyboard("{Home}{ArrowRight}");
    expect(document.activeElement).toBe(firstSwatch);

    await user.tab();
    expect(document.activeElement).toBe(within(dialog).getByTestId("sheet-tab-color-custom"));
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(firstSwatch);

    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    const color = "#ffffff";
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));

    await waitFor(() => {
      expect(session.snapshot().workbook.sheet(sheetId).tabColor).toBe(color);
    });
    tab = within(container).getByRole("tab", { name: /Sheet1/ });
    const indicator = within(tab).getByTestId("sheet-tab-color-indicator");
    expect(indicator.getAttribute("data-color")).toBe("#ffffff");
    expect((indicator as HTMLElement).style.boxShadow).toContain("inset");
    expect(await within(document.body).findByText("Changed the tab color for Sheet1"))
      .toBeTruthy();

    await user.click(within(container).getByRole("button", { name: "All sheets" }));
    const allSheetsMenu = within(document.body).getByRole("menu", { name: "All sheets" });
    const whiteMarker = within(allSheetsMenu).getByTestId("all-sheets-tab-color-marker");
    expect(whiteMarker.getAttribute("data-color")).toBe("#ffffff");
    expect(whiteMarker.className).toContain("border-gray-500");
    await user.keyboard("{Escape}");

    const colored = session.snapshot();
    expect(colored.history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().workbook.sheet(sheetId).tabColor).toBeNull();
    expect(within(tab).queryByTestId("sheet-tab-color-indicator")).toBeNull();
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(colored.workbook.document());
    tab = within(container).getByRole("tab", { name: /Sheet1/ });
    expect(within(tab).getByTestId("sheet-tab-color-indicator").getAttribute("data-color"))
      .toBe("#ffffff");

    fireEvent.contextMenu(tab, { clientX: 120, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Tab color…" }));
    dialog = within(document.body).getByRole("dialog", { name: "Worksheet tab color" });
    await user.click(within(dialog).getByRole("radio", { name: "No tab color" }));
    await user.click(within(dialog).getByRole("button", { name: "Apply" }));
    expect(session.snapshot().workbook.sheet(sheetId).tabColor).toBeNull();
    expect(within(container).queryByTestId("sheet-tab-color-indicator")).toBeNull();
    expect(await within(document.body).findByText("Cleared the tab color for Sheet1"))
      .toBeTruthy();
    const cleared = session.snapshot();
    expect(cleared.history.undoDepth).toBe(colored.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(colored.workbook.document());
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(cleared.workbook.document());
  });

  it("reorders sheets through accessible commands and undo", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await user.click(within(container).getByRole("button", {name: "Add sheet"}));
    await user.click(within(container).getByRole("button", {name: "Add sheet"}));
    let tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet1", "Sheet2", "Sheet3"]);

    const before = session.snapshot();
    fireEvent.contextMenu(tabs[1], { clientX: 160, clientY: 300 });
    let menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    expect(within(menu).getByRole("menuitem", { name: "Move sheet left" })
      .hasAttribute("disabled")).toBe(false);
    expect(within(menu).getByRole("menuitem", { name: "Move sheet right" })
      .hasAttribute("disabled")).toBe(false);
    await user.click(within(menu).getByRole("menuitem", { name: "Move sheet left" }));

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet2", "Sheet1", "Sheet3"]);
    expect(await within(document.body).findByText("Moved Sheet2")).toBeTruthy();

    const moved = session.snapshot();
    expect(moved.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(moved.activeSheetId).toBe(before.activeSheetId);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet1", "Sheet2", "Sheet3"]);

    fireEvent.contextMenu(tabs[0], { clientX: 120, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    expect(within(menu).getByRole("menuitem", { name: "Move sheet left" })
      .hasAttribute("disabled")).toBe(true);
  });

  it("duplicates sheets and completes the accessible Move or Copy dialog", async () => {
    const user = userEvent.setup();
    const { container } = mount();
    await act(async () => {expect((await session.execute({kind: "cells.write", sheetId: session.snapshot().activeSheetId, writes: [{row: 0, col: 0, input: "copied value"}]})).status).toBe("committed");});
    await user.click(within(container).getByRole("button", {name: "Add sheet"}));

    let tabs = within(container).getAllByRole("tab");
    const before = session.snapshot();
    fireEvent.contextMenu(tabs[0], { clientX: 120, clientY: 300 });
    let menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Duplicate sheet" }));

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual([
      "Sheet1",
      "Sheet1 (2)",
      "Sheet2",
    ]);
    expect(tabs[1]?.getAttribute("aria-selected")).toBe("true");
    expect(session.snapshot().workbook.cell(session.snapshot().activeSheetId, {row: 0, col: 0})?.input).toBe("copied value");
    expect(await within(document.body).findByText("Copied Sheet1")).toBeTruthy();

    const duplicated = session.snapshot();
    expect(duplicated.history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet1", "Sheet2"]);

    fireEvent.contextMenu(tabs[0], { clientX: 120, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Move or copy…" }));
    let dialog = within(document.body).getByRole("dialog", { name: "Move or Copy" });
    const positionSelect = within(dialog).getByRole("combobox");
    expect(document.activeElement).toBe(positionSelect);
    const moveButton = within(dialog).getByRole("button", { name: "Move" });
    moveButton.focus();
    await user.tab();
    expect(document.activeElement).toBe(positionSelect);
    await user.tab({ shift: true });
    expect(document.activeElement).toBe(moveButton);
    await user.click(within(dialog).getByRole("button", { name: "Move" }));
    await waitFor(() => expect(within(document.body).queryByRole("dialog", {name: "Move or Copy"})).toBeNull());

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet2", "Sheet1"]);

    fireEvent.contextMenu(tabs[1], { clientX: 160, clientY: 300 });
    menu = within(document.body).getByRole("menu", { name: "Sheet actions" });
    await user.click(within(menu).getByRole("menuitem", { name: "Move or copy…" }));
    dialog = within(document.body).getByRole("dialog", { name: "Move or Copy" });
    await user.selectOptions(
      within(dialog).getByRole("combobox"),
      session.snapshot().workbook.sheets.find(sheet => sheet.name === "Sheet2")!.id,
    );
    await user.click(within(dialog).getByRole("checkbox"));
    await user.click(within(dialog).getByRole("button", { name: "Copy" }));

    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual([
      "Sheet1 (2)",
      "Sheet2",
      "Sheet1",
    ]);
    expect(tabs[0]?.getAttribute("aria-selected")).toBe("true");
    expect(session.snapshot().workbook.cell(session.snapshot().activeSheetId, {row: 0, col: 0})?.input).toBe("copied value");
    const copied = session.snapshot();
    expect(copied.history.undoDepth).toBe(before.history.undoDepth + 2);
    await act(async () => {await session.undo(); await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await act(async () => {await session.redo(); await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(copied.workbook.document());
  });

  it("reorders sheet tabs through pointer drag without activating the source sheet", async () => {
    const user = userEvent.setup();
    const { container } = mount();

    await user.click(within(container).getByRole("button", {name: "Add sheet"}));
    await user.click(within(container).getByRole("button", {name: "Add sheet"}));
    let tabs = within(container).getAllByRole("tab");
    await user.click(tabs[2]!);
    expect(tabs[2]!.getAttribute("aria-selected")).toBe("true");

    tabs.forEach((tab, index) => {
      vi.spyOn(tab, "getBoundingClientRect").mockReturnValue({
        bottom: 329,
        height: 29,
        left: 100 + index * 100,
        right: 180 + index * 100,
        top: 300,
        width: 80,
        x: 100 + index * 100,
        y: 300,
        toJSON: () => ({}),
      });
    });

    const before = session.snapshot();
    fireEvent.pointerDown(tabs[0]!, {
      button: 0,
      buttons: 1,
      clientX: 120,
      clientY: 315,
      isPrimary: true,
      pointerId: 44,
      pointerType: "mouse",
    });
    fireEvent.pointerMove(window, {
      button: 0,
      buttons: 1,
      clientX: 390,
      clientY: 315,
      isPrimary: true,
      pointerId: 44,
      pointerType: "mouse",
    });
    expect(within(container).getByTestId("sheet-tab-drop-indicator")).toBeTruthy();
    expect(tabs[0]!.getAttribute("data-dragging")).toBe("true");
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
    expect(session.snapshot().activeSheetId).toBe(before.activeSheetId);
    fireEvent.pointerUp(window, {
      button: 0,
      buttons: 0,
      clientX: 390,
      clientY: 315,
      isPrimary: true,
      pointerId: 44,
      pointerType: "mouse",
    });

    await waitFor(() => expect(within(container).getAllByRole("tab").map(tab => tab.textContent)).toEqual(["Sheet2", "Sheet3", "Sheet1"]));
    tabs = within(container).getAllByRole("tab");
    expect(tabs.map((tab) => tab.textContent)).toEqual(["Sheet2", "Sheet3", "Sheet1"]);
    expect(tabs[1]!.getAttribute("aria-selected")).toBe("true");
    expect(within(container).queryByTestId("sheet-tab-drop-indicator")).toBeNull();
    const moved = session.snapshot();
    expect(moved.history.undoDepth).toBe(before.history.undoDepth + 1);
    await act(async () => {await session.undo();});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().activeSheetId).toBe(before.activeSheetId);
    await act(async () => {await session.redo();});
    expect(session.snapshot().workbook.document()).toEqual(moved.workbook.document());
    expect(session.snapshot().activeSheetId).toBe(before.activeSheetId);
  });
});
